"""
Revenue Forecast - Revenue Forecasting Script
Forecast future revenue based on LM Work On Hand

Usage:
1. Install dependencies: pip install pandas openpyxl numpy
2. Close all Excel files [WARNING]
3. Ensure data files are available (LM_Work_On_Hand.xlsx, Booked_Closed.xlsx, etc.)
4. Run: python forecast.py
"""
import numpy as np
from datetime import datetime, date, timedelta
import pandas as pd
import os


def generate_month_range(start_year, start_month, end_year, end_month):
    months = []
    year, month = start_year, start_month
    while (year, month) <= (end_year, end_month):
        months.append(f"{year}-{month:02d}")
        month += 1
        if month > 12:
            month = 1
            year += 1
    return months


# ==================== Configuration Parameters ====================
# Forecast months - can be extended to any range (e.g., 2025-10 to 2026-12)

# Option 1:  # Forecast months
# FORECAST_MONTHS = ['2026-01']
FORECAST_MONTHS = ['2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06']

# Option 2: Generate range programmatically (uncomment to use)
# FORECAST_MONTHS = generate_month_range(2026, 1, 2026, 12)  # 2025-12 to 2026-12

CUTOFF_DATE = '2025-12-31'  # Cutoff date for LM Work On Hand

DETAIL_OUTPUT_MODE = False   # Set to True for detailed row-level output, False for summary only

BU_SEGMENT_FILTER = None



def load_lm_work_on_hand_from_db(return_detail=False, service_group_mapping_df=None, cutoff_date=None):
    print("\nLoading LM Work On Hand from Excel file...")
    cutoff_year = None
    cutoff_month = None
    if cutoff_date:
        try:
            cutoff_dt = pd.to_datetime(cutoff_date)
            cutoff_year = cutoff_dt.year
            cutoff_month = cutoff_dt.month
            print(f"  Filtering by cutoff date: {cutoff_date} (Year={cutoff_year}, Month={cutoff_month})")
        except Exception as e:
            print(f"  [WARNING] Invalid cutoff_date format '{cutoff_date}': {e}")
            print(f"  [WARNING] Will load all data without date filtering")

    # Load from Excel file if available
    excel_path = resolve_data_file('LM_Work_On_Hand.xlsx')
    if os.path.exists(excel_path):
        print(f"Loading from Excel: {excel_path}")
        df = pd.read_excel(excel_path, engine='openpyxl')
        
        # Filter by cutoff_date if provided (before other filters)
        if cutoff_year is not None and cutoff_month is not None:
            # Find Fiscal Year and Month columns
            fiscal_year_col = find_column(df, ['Fiscal Year', 'fiscal_year', 'fiscal year', 'year'])
            month_col = find_column(df, ['Month', 'month', 'fiscal_month', 'fiscal month'])
            
            if fiscal_year_col and month_col:
                # Convert Fiscal Year to numeric for comparison
                df_fiscal_year = pd.to_numeric(df[fiscal_year_col], errors='coerce')
                df_month = None
                try:
                    # First try to convert to numeric (if it's already a month number)
                    df_month = pd.to_numeric(df[month_col], errors='coerce')
                    
                    # If most values are NaN, try parsing as date
                    if df_month.isna().sum() > len(df) * 0.5:
                        month_dates = pd.to_datetime(df[month_col], errors='coerce')
                        if month_dates.notna().any():
                            df_month = month_dates.dt.month
                            print(f"  [INFO] Month column is in date format, extracted month values")
                except:
                    # If numeric conversion fails, try parsing as date
                    try:
                        month_dates = pd.to_datetime(df[month_col], errors='coerce')
                        if month_dates.notna().any():
                            df_month = month_dates.dt.month
                            print(f"  [INFO] Month column is in date format, extracted month values")
                    except:
                        pass
                
                if df_month is not None:
                    # Filter by Fiscal Year and Month
                    before_date_filter = len(df)
                    date_mask = (df_fiscal_year == cutoff_year) & (df_month == cutoff_month)
                    df = df[date_mask].copy()
                    after_date_filter = len(df)
                    filtered_count = before_date_filter - after_date_filter
                    if filtered_count > 0:
                        print(f"  Filtered by cutoff date: {filtered_count} rows removed, {after_date_filter} rows remaining")
                    elif after_date_filter == 0:
                        print(f"  [WARNING] No data found matching cutoff date (Year={cutoff_year}, Month={cutoff_month})")
                    else:
                        print(f"  [INFO] All {after_date_filter} rows match cutoff date (Year={cutoff_year}, Month={cutoff_month})")
                else:
                    print(f"  [WARNING] Cannot parse Month column for date filtering")
                    print(f"  [WARNING] Will load all data without date filtering")
            else:
                missing_cols = []
                if not fiscal_year_col:
                    missing_cols.append('Fiscal Year')
                if not month_col:
                    missing_cols.append('Month')
                print(f"  [WARNING] Cannot find columns for date filtering: {missing_cols}")
                print(f"  [WARNING] Will load all data without date filtering")
        
        # Filter 1: Filter out BU Segment = 'Software & Advisory'
        bu_segment_col = find_column(df, ['BU Segment', 'BU Segment.', 'bu segment', 'segment'])
        if bu_segment_col:
            before_filter = len(df)
            bu_segment_values = df[bu_segment_col].astype(str).str.strip()
            exclude_mask = ~(bu_segment_values.isin(['Software & Advisory', 'software & advisory', 
                                                      'Software & Advisory', 'S&A', 'S&a', 's&a']))
            df = df[exclude_mask].copy()
            after_filter = len(df)
            filtered_count = before_filter - after_filter
            if filtered_count > 0:
                print(f"  Filtered out {filtered_count} rows with BU Segment = 'Software & Advisory'")
                print(f"  Remaining rows: {after_filter}")
        else:
            print(f"  [WARNING] Cannot find BU Segment column, skipping filter")
        
        # Filter 2: Filter out Service Group = 'Ongoing Certification Services' and 'Software'
        service_group_col = find_column(df, ['Service Group', 'service_group', 'service group'])
        if service_group_col and service_group_col in df.columns:
            before_filter = len(df)
            service_group_values = df[service_group_col].astype(str).str.strip()
            exclude_mask = ~(service_group_values.isin(['Ongoing Certification Services', 'Software',
                                                        'ongoing certification services', 'software',
                                                        'ONGOING CERTIFICATION SERVICES', 'SOFTWARE']))
            df = df[exclude_mask].copy()
            after_filter = len(df)
            filtered_count = before_filter - after_filter
            if filtered_count > 0:
                print(f"  Filtered out {filtered_count} rows with Service Group = 'Ongoing Certification Services' or 'Software'")
                print(f"  Remaining rows: {after_filter}")
        else:
            print(f"  [WARNING] Service Group column not found, cannot filter")

        # Find amount column
        amount_col = find_column(df, ['Order Subtoal@CY budget Rate', 'Order Subtotal@CY budget Rate', 'amount',
                                      'order subtotal budget rate'])
        woh_group_col = find_column(df, ['WOH Group', 'woh_group', 'woh group'])

        if amount_col:
            # Convert to numeric
            df[amount_col] = pd.to_numeric(df[amount_col], errors='coerce').fillna(0)

            # Calculate total
            total = float(df[amount_col].sum())

            if woh_group_col and woh_group_col in df.columns:
                df = add_recognition_group_column(df, woh_group_col, 'woh_group')
                woh_group_str = df[woh_group_col].astype(str).str.strip()
                nono2re_mask = woh_group_str.str.contains('NonO2RE', case=False, na=False)
                o2re_mask = woh_group_str.str.contains('O2RE', case=False, na=False) & ~nono2re_mask

                total_o2re = float(df.loc[o2re_mask, amount_col].sum())
                total_nono2re = float(df.loc[nono2re_mask, amount_col].sum())
                o2re_count = o2re_mask.sum()
                nono2re_count = nono2re_mask.sum()

                print(f"  Total: ${total:,.2f} ({len(df)} rows)")
                print(f"  O2RE-Work on Hand: ${total_o2re:,.2f} ({o2re_count} rows)")
                print(f"  NonO2RE-Work On Hand: ${total_nono2re:,.2f} ({nono2re_count} rows)")
                print(f"  Verification: O2RE + NonO2RE = ${total_o2re + total_nono2re:,.2f} (should match Total)")
                if service_group_mapping_df is not None:
                    df = add_service_group_column(df, service_group_mapping_df, source_column_name='Service Line Code')
                
                detail_df = df.copy()
                cutoff_month_col = find_column(detail_df, ['Cut off Month', 'Cutoff Month', 'cutoff_month', 'cutoff month'])
                cou_col = find_column(detail_df, ['COU.', 'COU', 'cou'])
                sub_unit_col = find_column(detail_df, ['Sub Unit', 'sub_unit', 'COU_Sub_Unit'])
                poc_region_col = find_column(detail_df, ['POC Region.', 'POC Region', 'poc_region', 'POC Region'])
                poc_sub_region_col = find_column(detail_df, ['POC Sub-Region', 'POC Sub Region', 'poc sub-region'])
                service_group_col_detail = find_column(detail_df, ['Service Group', 'service_group', 'service group'])

                rename_map_detail = {}
                if cutoff_month_col:
                    rename_map_detail[cutoff_month_col] = 'Fiscal Month'
                if cou_col:
                    rename_map_detail[cou_col] = 'COU'
                if sub_unit_col:
                    rename_map_detail[sub_unit_col] = 'COU Sub Unit'
                if poc_region_col:
                    rename_map_detail[poc_region_col] = 'POC Region'
                if poc_sub_region_col:
                    rename_map_detail[poc_region_col] = 'POC Sub-Region'
                if service_group_col_detail:
                    rename_map_detail[service_group_col_detail] = 'Service Group'
                
                detail_df = detail_df.rename(columns=rename_map_detail)

                detail_df['LM_Work_Hand_Balance'] = pd.to_numeric(detail_df[amount_col], errors='coerce').fillna(0)

                keymatch_col = find_column(detail_df, ['KeyMatch', 'keymatch', 'key_match'])
                if not keymatch_col or keymatch_col not in detail_df.columns:
                    print("  [INFO] KeyMatch column not found, generating it...")

                    woh_group_col_final = find_column(detail_df, ['WOH Group', 'woh_group', 'woh group'])
                    service_group_col_final = find_column(detail_df, ['Service Group', 'service_group', 'service group'])
                    sub_unit_col_final = find_column(detail_df, ['COU Sub Unit', 'Sub Unit', 'sub_unit', 'sub unit'])
                    poc_region_col_final = find_column(detail_df, ['POC Sub-Region', 'POC Region', 'poc_region', 'poc region'])
                    fiscal_year_col_final = find_column(detail_df, ['Fiscal Year', 'fiscal_year', 'fiscal year', 'year'])
                    month_col_final = find_column(detail_df, ['Month', 'month', 'Fiscal Month'])

                    fiscal_year_col_orig = find_column(df, ['Fiscal Year', 'fiscal_year', 'fiscal year', 'year'])
                    month_col_orig = find_column(df, ['Month', 'month', 'fiscal_month', 'fiscal month'])

                    if fiscal_year_col_final and fiscal_year_col_final in detail_df.columns:
                        fiscal_year_series = pd.to_numeric(detail_df[fiscal_year_col_final], errors='coerce')
                    elif fiscal_year_col_orig and fiscal_year_col_orig in df.columns:
                        fiscal_year_series = pd.to_numeric(df[fiscal_year_col_orig], errors='coerce')
                    else:
                        fiscal_month_col_check = find_column(detail_df, ['Fiscal Month', 'Cut off Month', 'Cutoff Month'])
                        if fiscal_month_col_check and fiscal_month_col_check in detail_df.columns:
                            try:
                                fiscal_month_dates = pd.to_datetime(detail_df[fiscal_month_col_check], errors='coerce')
                                fiscal_year_series = fiscal_month_dates.dt.year
                            except:
                                fiscal_year_series = pd.Series([None] * len(detail_df))
                        else:
                            fiscal_year_series = pd.Series([None] * len(detail_df))

                    if month_col_final and month_col_final in detail_df.columns:
                        month_series = pd.to_numeric(detail_df[month_col_final], errors='coerce')
                    elif month_col_orig and month_col_orig in df.columns:
                        month_series = pd.to_numeric(df[month_col_orig], errors='coerce')
                    else:
                        fiscal_month_col_check = find_column(detail_df, ['Fiscal Month', 'Cut off Month', 'Cutoff Month'])
                        if fiscal_month_col_check and fiscal_month_col_check in detail_df.columns:
                            try:
                                fiscal_month_dates = pd.to_datetime(detail_df[fiscal_month_col_check], errors='coerce')
                                month_series = fiscal_month_dates.dt.month
                            except:
                                month_series = pd.Series([None] * len(detail_df))
                        else:
                            month_series = pd.Series([None] * len(detail_df))

                    def calculate_fcst_year_month(row_idx):
                        try:
                            year_val = fiscal_year_series.iloc[row_idx] if row_idx < len(fiscal_year_series) else None
                            month_val = month_series.iloc[row_idx] if row_idx < len(month_series) else None
                            
                            year = pd.to_numeric(year_val, errors='coerce')
                            month = pd.to_numeric(month_val, errors='coerce')
                            
                            if pd.notna(year) and pd.notna(month) and 1 <= month <= 12:
                                first_day = date(int(year), int(month), 1)
                                if month == 12:
                                    last_day = date(int(year) + 1, 1, 1)
                                else:
                                    last_day = date(int(year), int(month) + 1, 1)
                                last_day = last_day - timedelta(days=1)
                                return last_day
                            return None
                        except:
                            return None
                    
                    fcst_year_month_series = pd.Series([calculate_fcst_year_month(i) for i in range(len(detail_df))])
                    forecast_year_series = fcst_year_month_series.apply(lambda x: x.year if x is not None and pd.notna(x) else None)
                    fcst_month_series = fcst_year_month_series.apply(lambda x: x.month if x is not None and pd.notna(x) else None)
                    
                    if woh_group_col_final and woh_group_col_final in detail_df.columns:
                        woh_group_groups = detail_df[woh_group_col_final].astype(str).str.replace('-Work On Hand', '', regex=False).str.replace('-work on hand', '', regex=False).str.replace('-WORK ON HAND', '', regex=False).str.strip()
                    else:
                        woh_group_groups = pd.Series([''] * len(detail_df))

                    if service_group_col_final and service_group_col_final in detail_df.columns:
                        service_group_final = detail_df[service_group_col_final].astype(str).fillna('').str.strip()
                    else:
                        service_group_final = pd.Series([''] * len(detail_df))
                    
                    if sub_unit_col_final and sub_unit_col_final in detail_df.columns:
                        sub_unit_final = detail_df[sub_unit_col_final].astype(str).fillna('').str.strip()
                    else:
                        sub_unit_final = pd.Series([''] * len(detail_df))
                    
                    if poc_region_col_final and poc_region_col_final in detail_df.columns:
                        poc_region_final = detail_df[poc_region_col_final].astype(str).fillna('').str.strip()
                    else:
                        poc_region_final = pd.Series([''] * len(detail_df))
                    
                    def generate_keymatch(row_idx):
                        try:
                            woh_grp = str(woh_group_groups.iloc[row_idx]) if row_idx < len(woh_group_groups) else ''
                            svc_grp = str(service_group_final.iloc[row_idx]) if row_idx < len(service_group_final) else ''
                            sub_unit_val = str(sub_unit_final.iloc[row_idx]) if row_idx < len(sub_unit_final) else ''
                            poc_reg = str(poc_region_final.iloc[row_idx]) if row_idx < len(poc_region_final) else ''
                            fcst_year = str(forecast_year_series.iloc[row_idx]) if row_idx < len(forecast_year_series) and pd.notna(forecast_year_series.iloc[row_idx]) else ''
                            fcst_month = str(fcst_month_series.iloc[row_idx]) if row_idx < len(fcst_month_series) and pd.notna(fcst_month_series.iloc[row_idx]) else ''
                            
                            woh_grp = '' if woh_grp == 'None' or woh_grp == 'nan' or woh_grp == 'NaN' else woh_grp
                            svc_grp = '' if svc_grp == 'None' or svc_grp == 'nan' or svc_grp == 'NaN' else svc_grp
                            sub_unit_val = '' if sub_unit_val == 'None' or sub_unit_val == 'nan' or sub_unit_val == 'NaN' else sub_unit_val
                            poc_reg = '' if poc_reg == 'None' or poc_reg == 'nan' or poc_reg == 'NaN' else poc_reg
                            
                            keymatch = f"LM Work On Hand{woh_grp}{svc_grp}{sub_unit_val}{poc_reg}{fcst_year}-{fcst_month}"
                            return keymatch
                        except Exception as e:
                            return ''
                    
                    detail_df['KeyMatch'] = [generate_keymatch(i) for i in range(len(detail_df))]
                    print(f"  [OK] Generated KeyMatch column for {len(detail_df)} rows")
                else:
                    print(f"  [INFO] KeyMatch column already exists, using existing values")
                
                return (total, total_o2re, total_nono2re, detail_df)
            else:
                print(f"  [WARNING] WOH Group column not found, using total for all groups")
                detail_df = pd.DataFrame()
                return (total, total, 0.0, detail_df)

    print("[WARNING] Using hardcoded fallback value")
    fallback_total = 618738614.5790038
    detail_df = pd.DataFrame()
    return (fallback_total, fallback_total, 0.0, detail_df)


def load_tat_data(tat_file_path, service_group_mapping_df=None):
    """
    Load and process TAT Rate.xlsx with two sheets: TAT Rate Region and TAT Rate Table
    
    Args:
        tat_file_path: Path to TAT Rate.xlsx file
        service_group_mapping_df: Optional service group mapping dataframe
    
    Returns:
        tuple: (df_tat_region, df_tat_table) or (None, None) if loading fails
    """
    if not tat_file_path or not os.path.exists(tat_file_path):
        print(f"  [WARNING] TAT Rate.xlsx not found at {tat_file_path}")
        return None, None
    
    try:
        # Load both sheets
        print(f"\nLoading TAT Rate.xlsx...")
        excel_data = pd.read_excel(tat_file_path, engine='openpyxl', sheet_name=None)
        
        # Load TAT Rate Region sheet
        df_tat_region = None
        if 'TAT Rate Region' in excel_data:
            df_tat_region = excel_data['TAT Rate Region'].copy()
            print(f"  [OK] Loaded TAT Rate Region sheet: {len(df_tat_region)} rows")
        elif 'TAT Rate-Region' in excel_data:
            df_tat_region = excel_data['TAT Rate-Region'].copy()
            print(f"  [OK] Loaded TAT Rate-Region sheet: {len(df_tat_region)} rows")
        else:
            # Try to find sheet with 'region' in name (case-insensitive)
            for sheet_name in excel_data.keys():
                if 'region' in sheet_name.lower():
                    df_tat_region = excel_data[sheet_name].copy()
                    print(f"  [OK] Loaded {sheet_name} sheet as TAT Rate Region: {len(df_tat_region)} rows")
                    break
        
        # Load TAT Rate Table sheet
        df_tat_table = None
        if 'TAT Rate Table' in excel_data:
            df_tat_table = excel_data['TAT Rate Table'].copy()
            print(f"  [OK] Loaded TAT Rate Table sheet: {len(df_tat_table)} rows")
        else:
            # Try to find sheet with 'table' in name (case-insensitive)
            for sheet_name in excel_data.keys():
                if 'table' in sheet_name.lower() and 'region' not in sheet_name.lower():
                    df_tat_table = excel_data[sheet_name].copy()
                    print(f"  [OK] Loaded {sheet_name} sheet as TAT Rate Table: {len(df_tat_table)} rows")
                    break
        
        if df_tat_region is None:
            print(f"  [WARNING] TAT Rate Region sheet not found in TAT Rate.xlsx")
        if df_tat_table is None:
            print(f"  [WARNING] TAT Rate Table sheet not found in TAT Rate.xlsx")
        
        return df_tat_region, df_tat_table
        
    except Exception as e:
        print(f"  [ERROR] Failed to load TAT Rate.xlsx: {e}")
        import traceback
        traceback.print_exc()
        return None, None


def get_booked_closed_sheet_name(year, month):
    """
    Determine which sheet name to use in Booked_Closed.xlsx based on year and month

    Sheet mapping rules:
    - year=2024, month=1-4 → '2024P1'
    - year=2024, month=5-8 → '2024P2'
    - year=2024, month=9-12 → '2024P3'
    - year=2025, month=1-4 → '2025P1'
    - year=2025, month=5-8 → '2025P2'
    - year=2025, month=9-12 → '2025P3'
    - For other years → 'Export'

    Args:
        year: Fiscal year (e.g., 2024, 2025)
        month: Month number (1-12)

    Returns:
        str: Sheet name (e.g., '2024P1', '2025P2', '2025P3', 'Export')
    """
    if year == 2024 or year == 2025:
        if 1 <= month <= 4:
            return f"{year}P1"
        elif 5 <= month <= 8:
            return f"{year}P2"
        elif 9 <= month <= 12:
            return f"{year}P3"
        else:
            raise ValueError(f"Invalid month: {month} (must be 1-12)")
    else:
        return "Export"


def load_booked_closed_data(return_detail=False, service_group_mapping_df=None):
    print("\nLoading Booked Closed data...")
    excel_path = resolve_data_file('Booked_Closed.xlsx')
    if os.path.exists(excel_path):
        print(f"Loading from Excel: {excel_path}")
        try:
            excel_file = pd.ExcelFile(excel_path, engine='openpyxl')
            available_sheets = excel_file.sheet_names
            print(f"  Available sheets: {available_sheets}")

            results = {}
            detail_results = {} if return_detail else None
            for month in FORECAST_MONTHS:
                year, month_num = map(int, month.split('-'))
                prev_year = year - 1
                if prev_year >= 2025 and month_num >= 9:
                    potential_sheet = f"{prev_year}P3"
                    if potential_sheet in available_sheets:
                        sheet_name = potential_sheet
                    elif "Export" in available_sheets:
                        sheet_name = "Export"
                    else:
                        print(f"  [WARNING] Neither '{potential_sheet}' nor 'Export' found for {month}, skipping")
                        results[month] = 0
                        if return_detail:
                            detail_results[month] = None
                        continue
                else:
                    sheet_name = get_booked_closed_sheet_name(prev_year, month_num)
                    if sheet_name not in available_sheets:
                        print(f"  [WARNING] Sheet '{sheet_name}' not found for {month}, skipping")
                        results[month] = 0
                        if return_detail:
                            detail_results[month] = None
                        continue

                try:
                    df = pd.read_excel(excel_path, sheet_name=sheet_name, engine='openpyxl')
                    print(f"  {month}: Loading from sheet '{sheet_name}' ({len(df)} rows)")
                except Exception as e:
                    print(f"  [WARNING] Error loading sheet '{sheet_name}' for {month}: {e}")
                    results[month] = 0
                    if return_detail:
                        detail_results[month] = None
                    continue

                booked_closed_col = find_column(df, ['booked closed at same month', 'booked_closed_at_same_month',
                                                     'booked closed same month'])

                if not booked_closed_col:
                    print(f"  [WARNING] Cannot find 'Booked closed at same month' column in sheet '{sheet_name}'")
                    print(f"  Available columns: {list(df.columns)[:10]}...")
                    results[month] = 0
                    if return_detail:
                        detail_results[month] = None
                    continue

                fiscal_year_col = find_column(df, ['fiscal_year', 'Fiscal Year', 'year'])
                fiscal_month_col = find_column(df, ['fiscal_month', 'Fiscal Month', 'month', 'fiscal_period',
                                                    'fiscal period', 'period'])

                if not fiscal_year_col or not fiscal_month_col:
                    print(f"  [WARNING] Cannot find Fiscal Year or Fiscal Month columns in sheet '{sheet_name}'")
                    print(f"  Available columns: {list(df.columns)[:10]}...")
                    results[month] = 0
                    if return_detail:
                        detail_results[month] = None
                    continue

                df[fiscal_year_col] = pd.to_numeric(df[fiscal_year_col], errors='coerce')
                df[fiscal_month_col] = pd.to_numeric(df[fiscal_month_col], errors='coerce')

                df[booked_closed_col] = pd.to_numeric(df[booked_closed_col], errors='coerce').round(2).fillna(0)

                # Filter 1: Service Group != 'Software'
                service_group_col = find_column(df, ['Service Group', 'service_group', 'service group'])
                if service_group_col:
                    before_filter = len(df)
                    df = df[df[service_group_col].astype(str).str.strip() != 'Software'].copy()
                    after_filter = len(df)
                    filtered_count = before_filter - after_filter
                    if filtered_count > 0:
                        print(f"  {month}: Filtered out {filtered_count} rows with Service Group = 'Software'")
                else:
                    print(f"  {month}: [WARNING] Cannot find Service Group column, skipping filter")

                # Filter 2: BU Segment != 'S&A'
                bu_segment_col = find_column(df, ['BU Segment', 'BU Segment.', 'bu segment', 'segment'])
                if bu_segment_col:
                    before_filter = len(df)
                    bu_segment_values = df[bu_segment_col].astype(str).str.strip()
                    exclude_mask = ~(bu_segment_values.isin(['S&A', 'S&a', 's&a', 'S & A', 'S & a']))
                    df = df[exclude_mask].copy()
                    after_filter = len(df)
                    filtered_count = before_filter - after_filter
                    if filtered_count > 0:
                        print(f"  {month}: Filtered out {filtered_count} rows with BU Segment = 'S&A'")
                else:
                    print(f"  {month}: [WARNING] Cannot find BU Segment column, skipping filter")


                new_orders_col = find_column(df, ['New Orders or Open Orders', 'new orders or open orders', 
                                                   'New Orders or Open Orders.', 'new_orders_or_open_orders'])
                
                if new_orders_col and new_orders_col in df.columns:
                    print(f"  {month}: Found existing 'New Orders or Open Orders' column in Booked_Closed.xlsx")
                    if new_orders_col != 'New Orders or Open Orders':
                        df = df.rename(columns={new_orders_col: 'New Orders or Open Orders'})
                else:
                    order_line_dt_col = find_column(df, ['Order line creation MthYr', 'order_line_creation_mthyr', 
                                                          'order_line_creation_dt', 'order line creation', 
                                                          'creation_date', 'order_line_creation_date'])
                    task_ff_col = find_column(df, ['Task FF Month', 'task_ff_month', 'Task_fulfillmnt_complt_date',
                                                   'task_fulfillmnt_complt_date', 'task fulfillment', 'fulfillment_date'])
                    
                    if not order_line_dt_col:
                        order_line_dt_col = find_column(df, ['order_line_creation_dt', 'order_line_creation_date', 'order line creation'])
                    if not task_ff_col:
                        task_ff_col = find_column(df, ['Task_fulfillmnt_complt_date', 'task_fulfillmnt_complt_date', 'task fulfillment'])

                    if order_line_dt_col and task_ff_col:
                        try:
                            order_line_dt = pd.to_datetime(df[order_line_dt_col], errors='coerce')
                            task_ff_dt = pd.to_datetime(df[task_ff_col], errors='coerce')

                            if order_line_dt.notna().any():
                                df['Order_Line_Creation_MthYr'] = order_line_dt.dt.strftime('%b-%y')
                            else:
                                df['Order_Line_Creation_MthYr'] = df[order_line_dt_col].astype(str)
                            
                            if task_ff_dt.notna().any():
                                df['Task_FF_Month'] = task_ff_dt.dt.strftime('%b-%y')
                            else:
                                # If conversion failed, assume it's already formatted
                                df['Task_FF_Month'] = df[task_ff_col].astype(str)

                            df['New Orders or Open Orders'] = df.apply(
                                lambda row: 'New Orders' if str(row['Order_Line_Creation_MthYr']).strip() == str(row['Task_FF_Month']).strip() 
                                           else 'From LM Open Orders',
                                axis=1
                            )
                            
                            print(f"  {month}: Added 'New Orders or Open Orders' column")
                        except Exception as e:
                            print(f"  {month}: [WARNING] Error calculating 'New Orders or Open Orders': {e}")
                            df['New Orders or Open Orders'] = ''
                    else:
                        print(f"  {month}: [WARNING] Cannot find Order line creation or Task FF columns, cannot calculate 'New Orders or Open Orders'")
                        df['New Orders or Open Orders'] = ''

                # Filter 3: Filter out "From LM Open Orders"
                if 'New Orders or Open Orders' in df.columns:
                    before_filter = len(df)
                    df = df[df['New Orders or Open Orders'].astype(str).str.strip() != 'From LM Open Orders'].copy()
                    after_filter = len(df)
                    filtered_count = before_filter - after_filter
                    if filtered_count > 0:
                        print(f"  {month}: Filtered out {filtered_count} rows with 'New Orders or Open Orders' = 'From LM Open Orders'")
                        print(f"  {month}: Remaining rows after all filters: {after_filter}")

                fulfillment_system_col = find_column(df, ['fulfillment_system', 'fulfillment system', 'Fulfillment System'])
                if fulfillment_system_col:
                    df = add_recognition_group_column(df, fulfillment_system_col, 'fulfillment_system')

                if service_group_mapping_df is not None:
                    df = add_service_group_column(df, service_group_mapping_df, source_column_name='service_line_code')

                month_mask = (df[fiscal_year_col] == prev_year) & (df[fiscal_month_col] == month_num)
                filtered_rows = month_mask.sum()

                total_raw = df.loc[month_mask, booked_closed_col].sum()
                total = to_python_float(total_raw)
                results[month] = total

                if return_detail:
                    month_data = df[month_mask].copy()
                    if len(month_data) > 0:
                        month_data['Booked_Closed'] = month_data[booked_closed_col]
                        detail_results[month] = month_data
                    else:
                        detail_results[month] = None

                print(
                    f"  {month}: Found {filtered_rows} rows in sheet '{sheet_name}' (Fiscal Year={prev_year}, Fiscal Month={month_num})")
                print(f"  {month}: Booked Closed = ${total:,.2f}")

            print(f"[OK] Loaded Booked Closed data from Excel for {len(results)} months")
            if return_detail:
                return results, detail_results
            else:
                return results
        except Exception as e:
            print(f"  [WARNING] Error loading Excel: {e}")
            import traceback
            traceback.print_exc()

    excel_raw_path = resolve_data_file('Booked_Closed_Raw.xlsx')
    if os.path.exists(excel_raw_path):
        print(f"Loading raw data from Excel: {excel_raw_path}")
        df = pd.read_excel(excel_raw_path, engine='openpyxl')
        if service_group_mapping_df is not None:
            df = add_service_group_column(df, service_group_mapping_df, source_column_name='service_line_code')
        if return_detail:
            results, detail_results = calculate_booked_closed(df, FORECAST_MONTHS, return_detail=True)
            return results, detail_results
        else:
            return calculate_booked_closed(df, FORECAST_MONTHS, return_detail=False)

    print("[WARNING] No Booked Closed data found, using 0")
    if return_detail:
        return {month: 0 for month in FORECAST_MONTHS}, {month: None for month in FORECAST_MONTHS}
    else:
        return {month: 0 for month in FORECAST_MONTHS}


def _resuffix_keymatch(val, fcst_month):
    """Resuffix KeyMatch from -prev_month to -fcst_month for TAT lookup."""
    if val is None or fcst_month is None:
        return val
    v = str(val or '').strip()
    if not v or v in ('', 'nan', 'None'):
        return val
    parts = v.rsplit('-', 1)
    return (parts[0] + '-' + str(int(fcst_month))) if len(parts) == 2 else v


def _lookup_tat_cons_for_row(row, df_region, df_table, fcst_month):
    """
    Lookup TAT (Cons) for one LM WOH row.
    TAT (Cons) = IF(ISBLANK(Region), Subregion, Region).
    Uses KeyMatch(region) and KeyMatch(subregion) from row; resuffix for fcst_month.
    Returns float rate or 0.0 if no match.
    """
    k_reg = _resuffix_keymatch(row.get('KeyMatch(region)'), fcst_month)
    k_sub = _resuffix_keymatch(row.get('KeyMatch(subregion)'), fcst_month)
    k_reg = str(k_reg or '').strip() if k_reg and str(k_reg) not in ('', 'nan', 'None') else None
    k_sub = str(k_sub or '').strip() if k_sub and str(k_sub) not in ('', 'nan', 'None') else None
    rec = str(row.get('Recognition_Group', row.get('WOH Group', '')) or '').upper()
    is_o2re = 'O2RE' in rec and 'NONO2RE' not in rec
    type_val = 'O2Re' if is_o2re else 'NonO2Re'
    r_region = None
    r_sub = None
    if df_region is not None and len(df_region) > 0 and k_reg and 'KeyMatch(region)' in df_region.columns and 'Avg Rate(Region)' in df_region.columns:
        matches = df_region[df_region['KeyMatch(region)'].astype(str).str.strip().str.upper() == (k_reg or '').upper()]
        type_col = find_column(df_region, ['Type', 'type', 'Revenue Category'])
        if type_col and len(matches) > 0:
            t = matches[type_col].astype(str).str.strip().str.upper()
            m = matches[t.str.contains('O2RE', na=False) & ~t.str.contains('NONO2RE', na=False)] if type_val == 'O2Re' else matches[t.str.contains('NONO2RE', na=False)]
            if len(m) > 0:
                ar = pd.to_numeric(m['Avg Rate(Region)'], errors='coerce').dropna()
                if len(ar) > 0:
                    r_region = float(ar.iloc[0])
        elif len(matches) > 0:
            ar = pd.to_numeric(matches['Avg Rate(Region)'], errors='coerce').dropna()
            if len(ar) > 0:
                r_region = float(ar.iloc[0])
    if df_table is not None and len(df_table) > 0 and k_sub and 'KeyMatch(subregion)' in df_table.columns and 'Avg Rate' in df_table.columns:
        matches = df_table[df_table['KeyMatch(subregion)'].astype(str).str.strip().str.upper() == (k_sub or '').upper()]
        type_col = find_column(df_table, ['Type', 'type', 'Source', 'Revenue Category'])
        if type_col and len(matches) > 0:
            t = matches[type_col].astype(str).str.strip().str.upper()
            m = matches[t.str.contains('O2RE', na=False) & ~t.str.contains('NONO2RE', na=False)] if type_val == 'O2Re' else matches[t.str.contains('NONO2RE', na=False)]
            if len(m) > 0:
                ar = pd.to_numeric(m['Avg Rate'], errors='coerce').dropna()
                if len(ar) > 0:
                    r_sub = float(ar.iloc[0])
        elif len(matches) > 0:
            ar = pd.to_numeric(matches['Avg Rate'], errors='coerce').dropna()
            if len(ar) > 0:
                r_sub = float(ar.iloc[0])
    tat = r_region if (r_region is not None and r_region != 0) else (r_sub if (r_sub is not None and r_sub != 0) else 0.0)
    return float(tat)


def filter_tat_dfs_for_forecast(df_tat_region, df_tat_table, year, month_num):
    """Return TAT data as-is. Matching is by KeyMatch only; other columns are irrelevant."""
    out_region = df_tat_region.copy() if df_tat_region is not None and len(df_tat_region) > 0 else None
    out_table = df_tat_table.copy() if df_tat_table is not None and len(df_tat_table) > 0 else None
    return out_region, out_table


def merge_tat_data_and_calculate_rates(lm_woh_detail_df, df_tat_region, df_tat_table, year, month_num, region_mapping_df=None):
    """
    Calculate O2RE Turnover Rate and NonO2RE Turnover Rate per user spec:
    
    1. TAT Rate Region: match KeyMatch(region) with LM_Work_On_Hand KeyMatch(region),
       get Avg Rate(Region) split by Type -> O2RE_Avg Rate(Region), NonO2RE_Avg Rate(Region)
    2. TAT Rate Table: match KeyMatch(subregion) with LM_Work_On_Hand KeyMatch(subregion),
       get Avg Rate split by Type -> O2RE_Avg Rate(subregion), NonO2RE_Avg Rate(subregion)
    3. TAT (Cons) = IF(ISBLANK(Region), Subregion, Region) per row
    4. Avg Rate boundary: IF(r < 0 || r > 0.85, 0, r) per DAX2PY.md
    5. Average of TAT Rate = simple average of all matched TAT (Cons) values (like PowerBI)
    """
    if lm_woh_detail_df is None or len(lm_woh_detail_df) == 0:
        return 0.0, 0.0
    if (df_tat_region is None or len(df_tat_region) == 0) and (df_tat_table is None or len(df_tat_table) == 0):
        return 0.0, 0.0
    
    if BU_SEGMENT_FILTER and len(lm_woh_detail_df) > 0:
        bu_col = find_column(lm_woh_detail_df, ['BU Segment', 'BU Segment.', 'bu segment', 'segment'])
        if bu_col and bu_col in lm_woh_detail_df.columns:
            before = len(lm_woh_detail_df)
            lm_woh_filtered = lm_woh_detail_df[lm_woh_detail_df[bu_col].astype(str).str.strip().str.upper() == BU_SEGMENT_FILTER.upper()].copy()
            if len(lm_woh_filtered) > 0:
                lm_woh_detail_df = lm_woh_filtered
                print(f"  [TAT] Filtered LM WOH by BU Segment = '{BU_SEGMENT_FILTER}': {before} -> {len(lm_woh_detail_df)} rows")
    
    print(f"  [TAT] Forecast {year}-{month_num:02d}: matching by KeyMatch only (no Fiscal Year/Month filter)")
    
    df_tat_region_f, df_tat_table_f = filter_tat_dfs_for_forecast(df_tat_region, df_tat_table, year, month_num)
    if df_tat_region_f is not None:
        print(f"  [TAT] df_tat_region: {len(df_tat_region_f)} rows")
    else:
        df_tat_region_f = pd.DataFrame()
    if df_tat_table_f is not None:
        print(f"  [TAT] df_tat_table: {len(df_tat_table_f)} rows")
    else:
        df_tat_table_f = pd.DataFrame()
    
    if 'Service Line Code' in lm_woh_detail_df.columns:
        def _slc_to_str(val):
            if pd.isna(val):
                return ''
            s = str(val).strip()
            if not s:
                return ''
            if '.' in s:
                s = s.rstrip('0').rstrip('.')
            return s
        lm_woh_detail_df['Service Line Code'] = lm_woh_detail_df['Service Line Code'].astype(str).apply(_slc_to_str)
    
    keymatch_region_col = 'KeyMatch(region)'
    keymatch_subregion_col = 'KeyMatch(subregion)'
    
    if BU_SEGMENT_FILTER:
        bu_col_r = find_column(df_tat_region_f, ['BU Segment', 'BU Segment.', 'bu segment', 'segment'])
        if bu_col_r and bu_col_r in df_tat_region_f.columns and len(df_tat_region_f) > 0:
            df_tat_region_f = df_tat_region_f[df_tat_region_f[bu_col_r].astype(str).str.strip().str.upper() == BU_SEGMENT_FILTER.upper()].copy()
        bu_col_t = find_column(df_tat_table_f, ['BU Segment', 'BU Segment.', 'bu segment', 'segment'])
        if bu_col_t and bu_col_t in df_tat_table_f.columns and len(df_tat_table_f) > 0:
            df_tat_table_f = df_tat_table_f[df_tat_table_f[bu_col_t].astype(str).str.strip().str.upper() == BU_SEGMENT_FILTER.upper()].copy()
    
    if len(df_tat_region_f) > 0 or len(df_tat_table_f) > 0:
        print(f"  [TAT] O2RE & NonO2RE: using TAT for fcst month {month_num}; Region rows={len(df_tat_region_f)}, Table rows={len(df_tat_table_f)}")
    
    def _resuffix(s, m):
        v = str(s or '').strip()
        if not v or v in ('', 'nan', 'None'):
            return None
        parts = v.rsplit('-', 1)
        return (parts[0] + '-' + str(int(m))) if len(parts) == 2 else v
    
    recognition_col = find_column(lm_woh_detail_df, ['Recognition_Group', 'WOH Group', 'woh_group'])
    if not recognition_col:
        print("  [WARNING] Recognition_Group not found in lm_woh_detail_df")
        return 0.0, 0.0
    
    balance_col = find_column(lm_woh_detail_df, ['LM_Work_Hand_Balance', 'Order Subtoal@CY budget Rate', 
                                                  'Order Subtotal@CY budget Rate', 'amount'])
    if not balance_col:
        print("  [WARNING] Balance column not found in lm_woh_detail_df")
    
    region_key_col = 'KeyMatch(region)'
    subregion_key_col = 'KeyMatch(subregion)'
    
    # Collect (balance, tat_cons) per row for weighted average (matches PowerBI: Rev fcst-tat = Sum(LM WoH * TAT per row))
    o2re_balance_tat_pairs = []  # [(balance, tat), ...]
    nono2re_balance_tat_pairs = []
    
    o2re_sub_avg = None
    nono2re_sub_avg = None
    if len(df_tat_table_f) > 0 and 'Avg Rate' in df_tat_table_f.columns:
        pr_col = find_column(df_tat_table_f, ['Period', 'period', 'Fiscal Month', 'Month'])
        tat_type_col = find_column(df_tat_table_f, ['Type', 'type', 'Source', 'Revenue Category'])
        if pr_col:
            m_all = df_tat_table_f[df_tat_table_f[pr_col].astype(str).str.strip() == str(month_num)]
            if tat_type_col and len(m_all) > 0:
                t = m_all[tat_type_col].astype(str).str.strip().str.upper()
                m_o2re = m_all[t.str.contains('O2RE', na=False) & ~t.str.contains('NONO2RE', na=False)]
                m_nono2re = m_all[t.str.contains('NONO2RE', na=False)]
                if len(m_o2re) > 0:
                    ar = pd.to_numeric(m_o2re['Avg Rate'], errors='coerce').dropna()
                    if len(ar) > 0:
                        o2re_sub_avg = float(ar.mean())
                if len(m_nono2re) > 0:
                    ar = pd.to_numeric(m_nono2re['Avg Rate'], errors='coerce').dropna()
                    if len(ar) > 0:
                        nono2re_sub_avg = float(ar.mean())
    
    for idx, row in lm_woh_detail_df.iterrows():
        rec = str(row.get(recognition_col, '')).upper()
        is_o2re = 'O2RE' in rec and 'NONO2RE' not in rec
        type_val = 'O2Re' if is_o2re else 'NonO2Re'
        
        k_region = str(row.get(keymatch_region_col, '')).strip()
        k_sub = str(row.get(keymatch_subregion_col, '')).strip()
        k_region = None if not k_region or k_region in ('nan', 'None') else k_region
        k_sub = None if not k_sub or k_sub in ('nan', 'None') else k_sub
        k_region_fcst = _resuffix(k_region, month_num) if k_region else None
        k_sub_fcst = _resuffix(k_sub, month_num) if k_sub else None
        
        if not k_region_fcst and not k_sub_fcst:
            continue
        
        o2re_region_rate = None
        nono2re_region_rate = None
        o2re_sub_rate = None
        nono2re_sub_rate = None
        
        if len(df_tat_region_f) > 0 and k_region_fcst and region_key_col in df_tat_region_f.columns and 'Avg Rate(Region)' in df_tat_region_f.columns:
            tat_type_col = find_column(df_tat_region_f, ['Type', 'type', 'Revenue Category'])
            region_keys = df_tat_region_f[region_key_col].astype(str).str.strip()
            matches = df_tat_region_f[region_keys.str.upper() == k_region_fcst.upper()]
            def _get_region_rate(m_sel):
                ar = pd.to_numeric(m_sel['Avg Rate(Region)'], errors='coerce').dropna()
                if len(ar) > 0:
                    return float(ar.iloc[0])
                return None
            if tat_type_col and len(matches) > 0:
                t = matches[tat_type_col].astype(str).str.strip().str.upper()
                m_o2re = matches[t.str.contains('O2RE', na=False) & ~t.str.contains('NONO2RE', na=False)]
                m_nono2re = matches[t.str.contains('NONO2RE', na=False)]
                if len(m_o2re) > 0:
                    fy_col = find_column(df_tat_region_f, ['Fiscal Year', 'fiscal_year', 'year'])
                    m_sel = m_o2re.nlargest(1, fy_col) if fy_col and fy_col in m_o2re.columns else m_o2re.head(1)
                    o2re_region_rate = _get_region_rate(m_sel)
                if len(m_nono2re) > 0:
                    fy_col = find_column(df_tat_region_f, ['Fiscal Year', 'fiscal_year', 'year'])
                    m_sel = m_nono2re.nlargest(1, fy_col) if fy_col and fy_col in m_nono2re.columns else m_nono2re.head(1)
                    nono2re_region_rate = _get_region_rate(m_sel)
            elif len(matches) > 0:
                r = _get_region_rate(matches)
                if r is not None:
                    o2re_region_rate = nono2re_region_rate = r
        
        if len(df_tat_table_f) > 0 and k_sub_fcst and subregion_key_col in df_tat_table_f.columns:
            tat_type_col = find_column(df_tat_table_f, ['Type', 'type', 'Source', 'Revenue Category'])
            tat_keys = df_tat_table_f[subregion_key_col].astype(str).str.strip()
            matches = df_tat_table_f[tat_keys.str.upper() == k_sub_fcst.upper()]
            if tat_type_col and len(matches) > 0:
                t = matches[tat_type_col].astype(str).str.strip().str.upper()
                m_o2re = matches[t.str.contains('O2RE', na=False) & ~t.str.contains('NONO2RE', na=False)]
                m_nono2re = matches[t.str.contains('NONO2RE', na=False)]
                def _get_sub_rate(m_sel):
                    for col in ['%TAT', 'Avg Rate', 'Avg Rate adj']:
                        if col in df_tat_table_f.columns:
                            ar = pd.to_numeric(m_sel[col], errors='coerce').dropna()
                            if len(ar) > 0 and ar.iloc[0] != 0:
                                v = float(ar.iloc[0])
                                if col == '%TAT' and v > 1:
                                    v = v / 100.0
                                return v
                    return None
                if len(m_o2re) > 0:
                    fy_col = find_column(df_tat_table_f, ['Fiscal Year', 'fiscal_year', 'year'])
                    m_sel = m_o2re.nlargest(1, fy_col) if fy_col and fy_col in m_o2re.columns else m_o2re
                    o2re_sub_rate = _get_sub_rate(m_sel)
                if len(m_nono2re) > 0:
                    fy_col = find_column(df_tat_table_f, ['Fiscal Year', 'fiscal_year', 'year'])
                    m_sel = m_nono2re.nlargest(1, fy_col) if fy_col and fy_col in m_nono2re.columns else m_nono2re
                    nono2re_sub_rate = _get_sub_rate(m_sel)
            elif len(matches) > 0:
                o2re_sub_rate = nono2re_sub_rate = _get_sub_rate(matches)
        
        if type_val == 'O2Re':
            r_region = o2re_region_rate
            r_sub = o2re_sub_rate
        else:
            r_region = nono2re_region_rate
            r_sub = nono2re_sub_rate
        
        tat_cons = r_region if (r_region is not None and pd.notna(r_region) and r_region != 0) else (
            r_sub if (r_sub is not None and pd.notna(r_sub) and r_sub != 0) else (
                o2re_sub_avg if type_val == 'O2Re' else nono2re_sub_avg
            )
        )
        if tat_cons is None:
            continue
        tat_cons = float(tat_cons)
        # Clamp to [0, 0.85] per DAX2PY.md: Avg Rate = IF(r < 0 || r > 0.85, 0, r)
        tat_cons = 0.0 if (tat_cons < 0 or tat_cons > 0.85) else tat_cons
        
        bal = float(pd.to_numeric(row.get(balance_col, 0), errors='coerce')) if balance_col else 0.0
        if bal <= 0 or (bal != bal):  # skip NaN
            continue
        if is_o2re:
            o2re_balance_tat_pairs.append((bal, tat_cons))
        else:
            nono2re_balance_tat_pairs.append((bal, tat_cons))
    
    # Weighted average TAT = Sum(balance * tat) / Sum(balance) to match PowerBI row-level Rev fcst-tat
    def _weighted_tat(pairs):
        if not pairs:
            return 0.0
        total_bal = sum(b for b, _ in pairs)
        if total_bal <= 0:
            return 0.0
        weighted_sum = sum(b * t for b, t in pairs)
        return weighted_sum / total_bal
    o2re_turnover_rate = _weighted_tat(o2re_balance_tat_pairs)
    nono2re_turnover_rate = _weighted_tat(nono2re_balance_tat_pairs)
    o2re_turnover_rate = min(0.85, max(0.0, o2re_turnover_rate))
    nono2re_turnover_rate = min(0.85, max(0.0, nono2re_turnover_rate))
    o2re_turnover_rate = round(o2re_turnover_rate, 4)
    nono2re_turnover_rate = round(nono2re_turnover_rate, 4)
    print(f"  O2RE TAT Rate: {o2re_turnover_rate:.4f} ({o2re_turnover_rate*100:.2f}%), matched={len(o2re_balance_tat_pairs)} rows (weighted avg by balance)")
    print(f"  NonO2RE TAT Rate: {nono2re_turnover_rate:.4f} ({nono2re_turnover_rate*100:.2f}%), matched={len(nono2re_balance_tat_pairs)} rows (weighted avg by balance)")
    
    return o2re_turnover_rate, nono2re_turnover_rate


def calculate_booked_closed(df, months, return_detail=False):
    results = {}
    data = df.copy()

    fiscal_year_col = find_column(data, ['Fiscal Year', 'fiscal_year', 'fiscal year', 'year'])
    fiscal_period_col = find_column(data, ['Fiscal Period', 'fiscal_period', 'fiscal period', 'month', 'period'])
    order_line_dt_col = find_column(data, ['order_line_creation_dt', 'order line creation', 'creation_date',
                                           'order_line_creation_date'])
    task_ff_dt_col = find_column(data,
                                 ['Task_fulfillmnt_complt_date', 'task_fulfillmnt_complt_date', 'task fulfillment',
                                  'fulfillment_date'])
    fulfillment_budget_col = find_column(data, ['Fulfillment Complete USD Budget Rate', 'fulfillmnt_complt_budget_rate',
                                                'fulfillment complete usd budget rate',
                                                'fulfillment complete budget rate'])
    hold_budget_col = find_column(data, ['Fulfillment Hold Budget Rate', 'hold_amt_budget_usd',
                                         'fulfillment hold budget rate', 'hold budget rate'])
    service_group_col = find_column(data, ['service_group', 'service group', 'Service Group'])

    # Basic guards - check for required columns
    required_cols = [fiscal_year_col, fiscal_period_col, order_line_dt_col, task_ff_dt_col, fulfillment_budget_col,
                     hold_budget_col]
    missing_cols = [i for i, col in enumerate(required_cols) if not col]

    if missing_cols:
        print("  [WARNING] Missing required columns for Booked Closed calculation:")
        col_names = ['Fiscal Year', 'Fiscal Period', 'order_line_creation_dt', 'Task_fulfillmnt_complt_date',
                     'Fulfillment Complete USD Budget Rate', 'Fulfillment Hold Budget Rate']
        for idx in missing_cols:
            print(f"    - {col_names[idx]}")
        print("  Returning zeros")
        return {m: 0 for m in months}

    # Filter out 'Ongoing Certification Services' if present
    if service_group_col and service_group_col in data.columns:
        before_filter = len(data)
        data = data[data[service_group_col] != 'Ongoing Certification Services']
        after_filter = len(data)
        if before_filter != after_filter:
            print(f"  Filtered out 'Ongoing Certification Services': {before_filter - after_filter} rows removed")

    # Fiscal Year > 2023, if available
    try:
        fiscal_year_numeric = pd.to_numeric(data[fiscal_year_col], errors='coerce')
        before_filter = len(data)
        data = data[fiscal_year_numeric > 2023]
        after_filter = len(data)
        if before_filter != after_filter:
            print(f"  Filtered by Fiscal Year > 2023: {before_filter - after_filter} rows removed")
    except Exception as e:
        print(f"  [WARNING] Warning: Could not filter by Fiscal Year: {e}")

    # Convert dates to datetime
    try:
        data[order_line_dt_col] = pd.to_datetime(data[order_line_dt_col], errors='coerce')
        data[task_ff_dt_col] = pd.to_datetime(data[task_ff_dt_col], errors='coerce')
    except Exception as e:
        print(f"  [WARNING] Error converting dates: {e}")
        return {m: 0 for m in months}

    # Calculation Steps:
    # Step 1: Order line creation MthYr = FORMAT(order_line_creation_dt,"MMM-YY")
    data['Order_Line_Creation_MthYr'] = data[order_line_dt_col].dt.strftime('%b-%y')

    # Step 2: Task FF Month = Format(Task_fulfillmnt_complt_date,"Mmm-YY")
    data['Task_FF_Month'] = data[task_ff_dt_col].dt.strftime('%b-%y')

    # Step 3: New Orders or Open Orders = IF(Order line creation MthYr == Task FF Month, "New Orders", "From Open Orders")
    data['New_Orders_or_Open_Orders'] = data.apply(
        lambda row: 'New Orders' if row['Order_Line_Creation_MthYr'] == row['Task_FF_Month'] else 'From Open Orders',
        axis=1
    )

    # Alternative: vectorized approach (faster)
    data['New_Orders'] = (data['Order_Line_Creation_MthYr'] == data['Task_FF_Month'])

    # Step 4: Fulfillment-Hold Budget Rate = Fulfillment Complete USD Budget Rate - Fulfillment Hold Budget Rate
    fulfillment_budget_numeric = pd.to_numeric(data[fulfillment_budget_col], errors='coerce').fillna(0)
    hold_budget_numeric = pd.to_numeric(data[hold_budget_col], errors='coerce').fillna(0)
    data['Fulfillment_Hold_Budget_Rate'] = fulfillment_budget_numeric - hold_budget_numeric

    # Step 5: Booked closed at same month = IF(New Orders or Open Orders == "New Orders", Fulfillment-Hold Budget Rate, BLANK())
    # In Python, BLANK() becomes NaN or 0. We use 0 for consistency
    data['Booked_Closed_at_Same_Month'] = data.apply(
        lambda row: row['Fulfillment_Hold_Budget_Rate'] if row['New_Orders'] else 0,
        axis=1
    )

    # Alternative vectorized approach (faster and more efficient)
    data['Booked_Closed_Same_Month'] = data['Fulfillment_Hold_Budget_Rate'].where(data['New_Orders'], 0)

    # Add Recognition_Group column based on fulfillment_system
    fulfillment_system_col = find_column(data, ['fulfillment_system', 'fulfillment system', 'Fulfillment System'])
    if fulfillment_system_col and fulfillment_system_col in data.columns:
        data = add_recognition_group_column(data, fulfillment_system_col, 'fulfillment_system')
    else:
        # If fulfillment_system column not found, try to infer from other columns
        data['Recognition_Group'] = None

    detail_results = {} if return_detail else None

    # Aggregate per requested months by Fiscal Year and Fiscal Period
    for month in months:
        year, month_num = map(int, month.split('-'))

        # Filter by Fiscal Year and Fiscal Period
        fiscal_year_numeric = pd.to_numeric(data[fiscal_year_col], errors='coerce')
        fiscal_period_numeric = pd.to_numeric(data[fiscal_period_col], errors='coerce')

        month_mask = (fiscal_year_numeric == year) & (fiscal_period_numeric == month_num)
        total = data.loc[month_mask, 'Booked_Closed_Same_Month'].sum()
        # Ensure total is a pure Python float, not numpy or cell object
        results[month] = to_python_float(total)
        print(f"  {month}: Booked Closed = ${results[month]:,.2f} (Fiscal Year={year}, Fiscal Period={month_num})")

        if return_detail:
            # Create detailed DataFrame for this month
            month_data = data[month_mask].copy()
            if len(month_data) > 0:
                # Map columns according to requirements
                # All columns should already be mapped from load_booked_closed_data
                detail_df = month_data.copy()
                detail_df['Booked_Closed'] = detail_df['Booked_Closed_Same_Month']
                detail_results[month] = detail_df

    if return_detail:
        return results, detail_results
    else:
        return results


def load_excel_file(file_path, sheet_name=None):
    try:
        data = pd.read_excel(file_path, engine='openpyxl', sheet_name=sheet_name)

        # If multiple sheets were returned (sheet_name=None), select an appropriate one
        if isinstance(data, dict):
            if 'Export' in data:
                df = data['Export']
                sheet_selected = 'Export'
            else:
                first_sheet_name = next(iter(data.keys()))
                df = data[first_sheet_name]
                sheet_selected = first_sheet_name
        else:
            df = data
            sheet_selected = sheet_name

        sheet_msg = f" [sheet={sheet_selected}]" if sheet_selected else ""
        print(f"[OK] Loaded: {os.path.basename(file_path)}{sheet_msg} ({len(df)} rows)")
        return df
    except Exception as e:
        print(f"[ERROR] Failed to load {os.path.basename(file_path)}: {e}")
        return None


def load_606_new_orders_data():
    print("\nLoading 606 new orders data...")
    
    excel_path = resolve_data_file('606 new orders.xlsx')
    if os.path.exists(excel_path):
        print(f"Loading from Excel: {excel_path}")
        try:
            df = load_excel_file(excel_path)
            if df is None or len(df) == 0:
                print("  [WARNING] 606 new orders.xlsx is empty or cannot be loaded")
                return {month: 0 for month in FORECAST_MONTHS}
            
            # Find required columns
            year_col = find_column(df, ['Year', 'year', 'Fiscal Year', 'fiscal_year', 'fiscal year'])
            month_col = find_column(df, ['MonthNumber', 'Fiscal Month', 'fiscal_month', 'fiscal month'])
            amount_col = find_column(df, ['606 Rev accrual(final) bud Rate', '606 Rev accrual(final) bud rate', 
                                          '606 rev accrual final bud rate', 'amount', 'budget rate'])
            
            if not year_col or not month_col or not amount_col:
                print("  [WARNING] Cannot find required columns in 606 new orders.xlsx")
                print(f"    Year column: {year_col}")
                print(f"    Month column: {month_col}")
                print(f"    Amount column: {amount_col}")
                return {month: 0 for month in FORECAST_MONTHS}
            
            # Convert to numeric
            df[year_col] = pd.to_numeric(df[year_col], errors='coerce')
            df[month_col] = pd.to_numeric(df[month_col], errors='coerce')
            df[amount_col] = pd.to_numeric(df[amount_col], errors='coerce').fillna(0)
            
            # Filter Year > 2023 (as per PowerBI logic)
            df = df[df[year_col] > 2023]
            
            results = {}
            for month in FORECAST_MONTHS:
                year, month_num = map(int, month.split('-'))
                prev_year = year - 1
                
                # Filter by prev_year and month_num
                month_mask = (df[year_col] == prev_year) & (df[month_col] == month_num)
                filtered_rows = month_mask.sum()
                
                # Sum the filtered "606 Rev accrual(final) bud Rate" values
                total = df.loc[month_mask, amount_col].sum()
                total = to_python_float(total)
                results[month] = total
                
                print(f"  {month}: Found {filtered_rows} rows (Year={prev_year}, Month={month_num}), "
                      f"Booked Accrual Same Month = ${total:,.2f}")
            
            print(f"[OK] Loaded 606 new orders data for {len(results)} months")
            return results
            
        except Exception as e:
            print(f"  [WARNING] Error loading 606 new orders.xlsx: {e}")
            import traceback
            traceback.print_exc()
            return {month: 0 for month in FORECAST_MONTHS}
    else:
        print(f"  [WARNING] 606 new orders.xlsx not found at {excel_path}")
        return {month: 0 for month in FORECAST_MONTHS}


def load_606_new_orders_detail_data(prev_year, month_num, service_group_mapping_df=None):
    print(f"\nLoading 606 new orders detail data for Year={prev_year}, Month={month_num}...")
    
    excel_path = resolve_data_file('606 new orders.xlsx')
    if not os.path.exists(excel_path):
        print(f"  [WARNING] 606 new orders.xlsx not found at {excel_path}")
        return None
    
    try:
        df = load_excel_file(excel_path)
        if df is None or len(df) == 0:
            print("  [WARNING] 606 new orders.xlsx is empty or cannot be loaded")
            return None
        
        # Find required columns
        year_col = find_column(df, ['Year', 'year', 'Fiscal Year', 'fiscal_year', 'fiscal year'])
        month_col = find_column(df, ['MonthNumber', 'Fiscal Month'])
        open_order_walk_col = find_column(df, ['Open Order Walk', 'open order walk', 'OpenOrderWalk', 'open_order_walk'])
        
        if not year_col or not month_col:
            print("  [WARNING] Cannot find required columns (Year, Month) in 606 new orders.xlsx")
            return None
        
        # Convert to numeric
        df[year_col] = pd.to_numeric(df[year_col], errors='coerce')
        df[month_col] = pd.to_numeric(df[month_col], errors='coerce')
        
        # Filter by prev_year and month_num
        df = df[(df[year_col] == prev_year) & (df[month_col] == month_num)].copy()
        
        if len(df) == 0:
            print(f"  [INFO] No data found for Year={prev_year}, Month={month_num}")
            return None
        
        # Add Source column: Source = "O2Re" + Open Order Walk value
        if open_order_walk_col and open_order_walk_col in df.columns:
            df['Source'] = 'O2Re' + df[open_order_walk_col].astype(str)
        else:
            print("  [WARNING] Cannot find 'Open Order Walk' column, using empty Source")
            df['Source'] = ''
        
        # Add Recognition_Group using add_recognition_group_column function
        df = add_recognition_group_column(df, 'Source', 'woh_group')
        
        # Map columns to standard names
        cou_col = find_column(df, ['COU', 'cou'])
        sub_unit_col = find_column(df, ['Sub unit.', 'Sub unit', 'Sub Unit', 'sub_unit', 'sub unit'])
        service_group_col = find_column(df, ['Service Group. (groups)', 'Service Group. (groups)', 'Service Group (groups)', 
                                            'Service Group.', 'Service Group', 'service_group', 'service group'])
        poc_sub_region_col = find_column(df, ['POC Sub Region.', 'POC Sub Region', 'POC Sub-Region', 
                                             'poc_sub_region', 'poc sub region'])
        
        # Rename columns to standard names
        rename_map = {}
        if cou_col and cou_col != 'COU':
            rename_map[cou_col] = 'COU'
        if sub_unit_col and sub_unit_col != 'COU Sub Unit':
            rename_map[sub_unit_col] = 'COU Sub Unit'
        if service_group_col and service_group_col != 'Service Group':
            rename_map[service_group_col] = 'Service Group'
        if poc_sub_region_col and poc_sub_region_col != 'POC Sub-Region':
            rename_map[poc_sub_region_col] = 'POC Sub-Region'
        
        if rename_map:
            df = df.rename(columns=rename_map)
        
        # Remove duplicate columns
        df = df.loc[:, ~df.columns.duplicated()]
        
        # Ensure all required dimension columns exist
        dim_cols = ['Recognition_Group', 'COU', 'COU Sub Unit', 'Service Group', 'POC Sub-Region']
        for col in dim_cols:
            if col not in df.columns:
                df[col] = None if col != 'Service Group' else ''
        
        # Add Service Group mapping if provided
        if service_group_mapping_df is not None:
            # Find Service_Line_Code column in df
            service_line_code_col = find_column(df, ['Service_Line_Code', 'service_line_code', 'Service Line Code', 
                                                     'service line code', 'gl_service_code'])
            if service_line_code_col:
                df = add_service_group_column(df, service_group_mapping_df, source_column_name=service_line_code_col)
        
        print(f"  [OK] Loaded {len(df)} rows of 606 new orders detail data")
        return df
        
    except Exception as e:
        print(f"  [WARNING] Error loading 606 new orders detail data: {e}")
        import traceback
        traceback.print_exc()
        return None


def resolve_data_file(filename):
    script_dir = os.path.dirname(os.path.abspath(__file__))
    cwd = os.getcwd()
    project_root_guess = os.path.dirname(script_dir)

    candidates = [
        os.path.join(script_dir, 'data', filename),
        os.path.join(script_dir, filename),
        os.path.join(cwd, 'data', filename),
        os.path.join(project_root_guess, 'data', filename),
    ]

    for path in candidates:
        if os.path.exists(path):
            return path

    # Default to script_dir/data even if not found; the caller will error clearly
    return os.path.join(script_dir, 'data', filename)


def to_python_float(value):
    if value is None:
        return 0.0

    # Handle openpyxl Cell objects
    if hasattr(value, 'value'):
        value = value.value
        if value is None:
            return 0.0

    # Handle pandas/numpy types
    try:
        # First try direct float conversion
        result = float(value)
        return result
    except (ValueError, TypeError):
        pass

    # Try pd.to_numeric as fallback
    try:
        result = pd.to_numeric(value, errors='coerce')
        if pd.isna(result):
            return 0.0
        return float(result)
    except:
        return 0.0


def find_column(df, keywords):
    """Automatically find column name based on keywords"""
    for col in df.columns:
        if any(kw.lower() in col.lower() for kw in keywords):
            return col
    return None


def load_lookup_tables():
    service_group_mapping_df = None
    region_mapping_df = None
    
    # Load w_gbl_service_group_mappping_s table
    service_group_file = resolve_data_file('w_gbl_service_group_mappping_s.xlsx')
    if service_group_file and os.path.exists(service_group_file):
        try:
            service_group_mapping_df = load_excel_file(service_group_file)
            print(f"[OK] Loaded Service Group mapping table: {len(service_group_mapping_df)} rows")
        except Exception as e:
            print(f"[WARNING] Failed to load Service Group mapping table: {e}")
    else:
        print("[WARNING] Service Group mapping table not found (w_gbl_service_group_mappping_s.xlsx)")
    
    # Load w_gbl_region_map table
    region_map_file = resolve_data_file('w_gbl_region_map.xlsx')
    if region_map_file and os.path.exists(region_map_file):
        try:
            region_mapping_df = load_excel_file(region_map_file)
            print(f"[OK] Loaded Region mapping table: {len(region_mapping_df)} rows")
            if region_mapping_df is not None and len(region_mapping_df) > 0:
                print(f"  [DEBUG] Region mapping table columns: {list(region_mapping_df.columns)}")
                # Show sample data for debugging
                country_col_debug = find_column(region_mapping_df, ['country_name', 'country name', 'country', 'poc_country', 'POC Country'])
                subregion_col_debug = find_column(region_mapping_df, ['subregion_name', 'subregion name', 'subregion', 'poc_sub_region', 'POC Sub-Region', 'POC Sub Region'])
                if country_col_debug and subregion_col_debug:
                    print(f"  [DEBUG] Found country_col: '{country_col_debug}', subregion_col: '{subregion_col_debug}'")
                    sample_data = region_mapping_df[[country_col_debug, subregion_col_debug]].head(5)
                    print(f"  [DEBUG] Sample mapping data:")
                    print(sample_data.to_string())
                else:
                    print(f"  [WARNING] Could not find required columns in region mapping table")
        except Exception as e:
            print(f"[WARNING] Failed to load Region mapping table: {e}")
            import traceback
            traceback.print_exc()
    else:
        print(f"[WARNING] Region mapping table not found (w_gbl_region_map.xlsx)")
        print(f"  [DEBUG] Searched path: {region_map_file}")
    
    return service_group_mapping_df, region_mapping_df


def lookup_service_group(service_line_code, service_group_mapping_df):
    if service_group_mapping_df is None or pd.isna(service_line_code) or service_line_code == '':
        return None
    
    # Convert service_line_code to string for comparison (handle float values like 347.0 -> "347")
    service_line_code_str = str(service_line_code).replace('.0', '').strip() if pd.notna(service_line_code) else ''
    if service_line_code_str == '':
        return None

    # If service_line_code_str is not numeric (like "Recurring", "Non-Recurring"), skip lookup
    try:
        # Try to convert to number to check if it's numeric
        float(service_line_code_str)
        is_numeric = True
    except ValueError:
        # It's text (like "Recurring", "Non-Recurring"), don't lookup
        is_numeric = False
    
    if not is_numeric:
        # Don't lookup text values - they should not be in the mapping table
        return None
    
    # Find columns - try multiple possible column name variations
    gl_code_col = find_column(service_group_mapping_df, ['gl_service_line_code', 'gl service line code', 'service_line_code', 
                                                          'gl_service_code', 'gl service code', 'service line code'])
    service_group_col = find_column(service_group_mapping_df, ['service_group', 'service group', 'Service Group'])
    
    if not gl_code_col or not service_group_col:
        return None
    
    # Convert mapping table column to string for comparison
    gl_code_values = service_group_mapping_df[gl_code_col].astype(str).str.replace('.0', '', regex=False).str.strip()
    
    # IMPORTANT: Filter mapping table to only numeric codes before matching
    def is_numeric_str(val):
        try:
            float(str(val).strip())
            return True
        except ValueError:
            return False
    
    numeric_mask = gl_code_values.apply(is_numeric_str)
    mapping_df_filtered = service_group_mapping_df[numeric_mask].copy()
    gl_code_values_filtered = gl_code_values[numeric_mask]
    
    # Try exact match first (only on numeric codes)
    matches = mapping_df_filtered[gl_code_values_filtered == service_line_code_str]
    
    if len(matches) > 0:
        result = str(matches.iloc[0][service_group_col]).strip()
        return result
    
    # Try case-insensitive match
    matches_ci = mapping_df_filtered[gl_code_values_filtered.str.upper() == service_line_code_str.upper()]
    if len(matches_ci) > 0:
        result = str(matches_ci.iloc[0][service_group_col]).strip()
        return result
    
    return None


def add_service_group_column(df, service_group_mapping_df, source_column_name=None):
    if df is None or len(df) == 0:
        return df
    
    if 'Service Group' in df.columns:
        print(f"  [INFO] Removing existing 'Service Group' column (will be recalculated)")
        df = df.drop(columns=['Service Group'])
    
    # Step 1: Rename source column to Service_Line_Code
    source_col = None
    if source_column_name:
        all_cols = [col for col in df.columns if col != 'Service Group' and col.lower() != 'service group']
        for col in all_cols:
            if source_column_name.lower() in col.lower():
                source_col = col
                break
        
        if not source_col:
            print(f"  [WARNING] Source column '{source_column_name}' not found, trying auto-detect")
            source_col = None
    
    # Auto-detect source column if not specified or not found
    if not source_col:
        keywords_list = ['service_line_code', 'Service Line Code', 'gl_service_code', 
                        'service_group', 'Service Group.']
        for keyword in keywords_list:
            found = find_column(df, [keyword])
            if found and found != 'Service Group' and found.lower() != 'service group':
                source_col = found
                break
    
    if source_col and source_col in df.columns:
        # Convert to string first (before renaming) to ensure it's text format, not integer
        df[source_col] = df[source_col].astype(str).str.replace('.0', '', regex=False).str.strip()
        
        # Rename the column to Service_Line_Code
        if source_col != 'Service_Line_Code':
            df = df.rename(columns={source_col: 'Service_Line_Code'})
            print(f"  [OK] Renamed column '{source_col}' to 'Service_Line_Code'")
        else:
            print(f"  [OK] Column already named 'Service_Line_Code'")
    else:
        if 'Service_Line_Code' not in df.columns:
            df['Service_Line_Code'] = ''
            print(f"  [WARNING] Source column not found, Service_Line_Code set to empty")
    
    # Step 2: Lookup Service Group(code) using Service_Line_Code
    if 'Service_Line_Code' in df.columns:
        df['Service Group(code)'] = df['Service_Line_Code'].apply(
            lambda x: lookup_service_group(x, service_group_mapping_df) if pd.notna(x) and x != '' else None
        )
        
        # Step 2b: Calculate Service Group. = IF(ISBLANK(Service Group(code)), Service_Line_Code, Service Group(code))
        def determine_service_group(row):
            if pd.notna(row['Service Group(code)']) and row['Service Group(code)'] != '':
                return str(row['Service Group(code)']).strip()
            elif pd.notna(row['Service_Line_Code']) and row['Service_Line_Code'] != '':
                slc_str = str(row['Service_Line_Code']).strip()
                try:
                    float(slc_str.replace('.0', ''))
                    return slc_str
                except ValueError:
                    return slc_str
            else:
                return ''
        
        df['Service Group'] = df.apply(determine_service_group, axis=1).astype(str)
        
        # Clean up temporary column
        if 'Service Group(code)' in df.columns:
            df = df.drop(columns=['Service Group(code)'])
        
        print(f"  [OK] Added/Updated Service Group column using lookup from Service_Line_Code")
    else:
        df['Service Group'] = ''
        print(f"  [WARNING] Service_Line_Code column not found, Service Group set to empty")
    
    return df


def lookup_region_name(subregion_name, region_mapping_df):
    if region_mapping_df is None or pd.isna(subregion_name) or subregion_name == '':
        return None
    
    # Find columns
    subregion_col = find_column(region_mapping_df, ['subregion_name', 'subregion name', 'subregion', 'poc_sub_region'])
    region_col = find_column(region_mapping_df, ['region_name', 'region name', 'region', 'poc_region'])
    
    if subregion_col and region_col:
        matches = region_mapping_df[region_mapping_df[subregion_col] == subregion_name]
        if len(matches) > 0:
            return str(matches.iloc[0][region_col]).strip()
    
    return None


def lookup_subregion_from_country(country_name, region_mapping_df):
    if region_mapping_df is None or pd.isna(country_name) or country_name == '':
        return None
    
    # Find columns - try multiple possible column names
    country_col = find_column(region_mapping_df, ['country_name', 'country name', 'country', 'poc_country', 'POC Country'])
    subregion_col = find_column(region_mapping_df, ['subregion_name', 'subregion name', 'subregion', 'poc_sub_region', 'POC Sub-Region', 'POC Sub Region'])
    
    if not country_col or not subregion_col:
        # Debug: print available columns if lookup fails
        if region_mapping_df is not None and len(region_mapping_df) > 0:
            print(f"  [DEBUG] Region mapping table columns: {list(region_mapping_df.columns)}")
            print(f"  [DEBUG] Looking for country_col: {country_col}, subregion_col: {subregion_col}")
        return None
    
    # Convert to string for comparison (case-insensitive, strip whitespace)
    country_name_str = str(country_name).strip().upper()
    country_values = region_mapping_df[country_col].astype(str).str.strip().str.upper()
    matches = region_mapping_df[country_values == country_name_str]
    
    if len(matches) > 0:
        result = str(matches.iloc[0][subregion_col]).strip()
        return result
    
    return None


def add_recognition_group_column(df, source_col_name, source_type='woh_group'):
    if df is None or source_col_name is None or source_col_name not in df.columns:
        if df is not None:
            df['Recognition_Group'] = None
        return df
    
    # Convert to string and handle NaN
    source_values = df[source_col_name].astype(str).str.strip()
    
    # Define NonO2Re patterns
    nono2re_patterns = ['FLEX', 'Net New Order-NonO2Re', 'NonO2RE-Work On Hand', 'NonO2RE', 'Non-O2Re']
    
    # Define O2Re patterns
    o2re_patterns = ['Certification Testing', 'Non-Certification Testing and Services', 
                     'Net New Orders-O2Re', 'O2RE-Work On Hand', 'O2RE', 'O2Re New Orders']
    
    # Initialize Recognition_Group column with matching index
    recognition_group = pd.Series('', index=df.index, dtype=str)
    
    # Check for NonO2Re patterns (case-insensitive)
    for pattern in nono2re_patterns:
        mask = source_values.str.contains(pattern, case=False, na=False, regex=False)
        recognition_group.loc[mask] = 'NonO2Re'
    
    # Check for O2Re patterns (case-insensitive)
    for pattern in o2re_patterns:
        mask = source_values.str.contains(pattern, case=False, na=False, regex=False)
        recognition_group.loc[mask] = 'O2Re'
    
    # Handle special cases where NonO2RE might be matched by O2RE pattern
    # Ensure NonO2RE takes precedence
    nono2re_mask = source_values.str.contains('NonO2RE', case=False, na=False, regex=False)
    recognition_group.loc[nono2re_mask] = 'NonO2Re'
    
    # For values that don't match any pattern, try to infer from context
    # If still empty, set based on whether it contains "O2RE" (but not "NonO2RE")
    empty_mask = recognition_group == ''
    o2re_only_mask = source_values.str.contains('O2RE', case=False, na=False, regex=False) & ~nono2re_mask
    recognition_group.loc[empty_mask & o2re_only_mask] = 'O2Re'
    
    df['Recognition_Group'] = recognition_group
    
    return df


def calculate_detailed_forecast(month, year, month_num, prev_year,
                                lm_woh_detail_df, df_orders, df_tat_region, df_tat_table,
                                order_year_col, order_month_col, order_amount_col,
                                booked_closed_detail_df, previous_month_balances_dict,
                                booked_accrual_same_month=0.0,
                                service_group_mapping_df=None, region_mapping_df=None):

    # Common dimension columns for grouping (without Fiscal Year/Month)
    dim_cols = ['Recognition_Group', 'COU', 'COU Sub Unit', 'Service Group', 'POC Sub-Region']
    
    # Step 1: Prepare each data source with standardized columns
    # Then UNION all sources and group by dimensions
    
    # 1.1 Prepare LM Work On Hand data (Source: "LM Work On Hand")
    # lm_woh_prepared = None
    if lm_woh_detail_df is not None and len(lm_woh_detail_df) > 0:
        base_df = lm_woh_detail_df.copy()
        
        # Check if columns already exist with target names
        has_fiscal_month = 'Fiscal Month' in base_df.columns
        has_cou = 'COU' in base_df.columns
        has_cou_sub_unit = 'COU Sub Unit' in base_df.columns
        has_poc_sub_region = 'POC Sub-Region' in base_df.columns
        has_service_group = 'Service Group' in base_df.columns
        
        # Find source columns only if target columns don't exist
        cutoff_month_col = None if has_fiscal_month else find_column(base_df, ['Cut off Month', 'Cutoff Month', 'cutoff_month', 'cutoff month'])
        cou_col = None if has_cou else find_column(base_df, ['COU.', 'COU', 'cou'])
        sub_unit_col = None if has_cou_sub_unit else find_column(base_df, ['Sub Unit', 'sub_unit', 'sub unit'])
        poc_region_col = None if has_poc_sub_region else find_column(base_df, ['POC Region.', 'POC Region', 'poc_region', 'poc region'])
        service_group_col = None if has_service_group else find_column(base_df, ['Service Group', 'service_group', 'service group'])
        amount_col = find_column(base_df, ['Order Subtoal@CY budget Rate', 'Order Subtotal@CY budget Rate', 
                                                   'LM_Work_Hand_Balance', 'amount', 'order subtotal budget rate'])
        
        # Rename columns to standard names (only if target doesn't exist)
        rename_map = {}
        if cutoff_month_col and cutoff_month_col != 'Fiscal Month':
            rename_map[cutoff_month_col] = 'Fiscal Month'
        if cou_col and cou_col != 'COU':
            rename_map[cou_col] = 'COU'
        if sub_unit_col and sub_unit_col != 'COU Sub Unit':
            rename_map[sub_unit_col] = 'COU Sub Unit'
        if poc_region_col and poc_region_col != 'POC Sub-Region':
            rename_map[poc_region_col] = 'POC Sub-Region'
        if service_group_col and service_group_col != 'Service Group':
            rename_map[service_group_col] = 'Service Group'
        
        # Only rename if there are columns to rename
        if rename_map:
            base_df = base_df.rename(columns=rename_map)
        
        # Remove duplicate columns (keep first occurrence) to avoid groupby errors
        base_df = base_df.loc[:, ~base_df.columns.duplicated()]
        
        # Ensure required columns exist
        if 'LM_Work_Hand_Balance' not in base_df.columns:
            if amount_col and amount_col in base_df.columns:
                base_df['LM_Work_Hand_Balance'] = pd.to_numeric(base_df[amount_col], errors='coerce').fillna(0)
            else:
                base_df['LM_Work_Hand_Balance'] = 0
        
        # Add Fiscal Year (update to current year)
        base_df['Fiscal Year'] = year
        
        # Ensure all required columns exist (fill missing with None or 0)
        required_cols = ['Recognition_Group', 'Fiscal Year', 'Fiscal Month', 'COU', 'COU Sub Unit', 
                        'Service Group', 'POC Sub-Region', 'LM_Work_Hand_Balance']
        for col in required_cols:
            if col not in base_df.columns:
                base_df[col] = None if col != 'LM_Work_Hand_Balance' else 0
        
        # Ensure LM_Work_Hand_Balance column exists (double check)
        if 'LM_Work_Hand_Balance' not in base_df.columns:
            if amount_col and amount_col in base_df.columns:
                base_df['LM_Work_Hand_Balance'] = pd.to_numeric(base_df[amount_col], errors='coerce').fillna(0)
            else:
                base_df['LM_Work_Hand_Balance'] = 0
        
        # Group by dimensions
        group_cols = ['Recognition_Group', 'Fiscal Year', 'Fiscal Month', 'COU', 'COU Sub Unit', 
                     'Service Group', 'POC Sub-Region']
        # Remove columns that don't exist and ensure no duplicates
        group_cols = [col for col in group_cols if col in base_df.columns]
        group_cols = list(dict.fromkeys(group_cols))  # Remove duplicates while preserving order
        
        # Ensure we have at least Recognition_Group for grouping
        if 'Recognition_Group' not in group_cols and 'Recognition_Group' in base_df.columns:
            group_cols.insert(0, 'Recognition_Group')
        
        # Ensure all dimension columns exist
        for col in dim_cols:
            if col not in base_df.columns:
                base_df[col] = None if col != 'Service Group' else ''
        
        # Prepare LM WOH data with standardized columns (keep all rows, don't group yet)
        if all(col in base_df.columns for col in dim_cols) and 'LM_Work_Hand_Balance' in base_df.columns:
            lm_woh_prepared = base_df[dim_cols + ['LM_Work_Hand_Balance']].copy()
            lm_woh_prepared['Source'] = 'LM Work On Hand'
            lm_woh_prepared['Amount_Type'] = 'LM Work On Hand'
            lm_woh_prepared['Amount'] = pd.to_numeric(lm_woh_prepared['LM_Work_Hand_Balance'], errors='coerce').fillna(0)
            print(f"  [DEBUG] LM WOH prepared: {len(lm_woh_prepared)} rows, Amount sum: {lm_woh_prepared['Amount'].sum():,.2f}")
        else:
            missing_cols = [col for col in dim_cols if col not in base_df.columns]
            if 'LM_Work_Hand_Balance' not in base_df.columns:
                missing_cols.append('LM_Work_Hand_Balance')
            print(f"  [DEBUG] LM WOH preparation failed: missing columns {missing_cols}")
            print(f"  [DEBUG] Available columns: {list(base_df.columns)[:20]}")
            lm_woh_prepared = None
    else:
        lm_woh_prepared = None
    
    # 2. Prepare Orders data for this month
    # orders_filtered = None
    if df_orders is not None and order_year_col and order_month_col and order_amount_col:
        month_series = pd.to_numeric(df_orders[order_month_col], errors='coerce')
        orders_filtered = df_orders[
            (pd.to_numeric(df_orders[order_year_col], errors='coerce') == prev_year) &
            (month_series == month_num)
        ].copy()
        
        # Apply business filters
        service_group_col_ord = find_column(orders_filtered, ['service group'])
        billing_group_col = find_column(orders_filtered, ['billing type (groups)', 'billing type'])
        if service_group_col_ord:
            orders_filtered = orders_filtered[
                orders_filtered[service_group_col_ord] != 'Ongoing Certification Services']
        if billing_group_col:
            orders_filtered = orders_filtered[orders_filtered[billing_group_col].astype(str).str.upper() == 'OM']
        
        if len(orders_filtered) > 0:
            has_fiscal_year = 'Fiscal Year' in orders_filtered.columns
            has_fiscal_month = 'Fiscal Month' in orders_filtered.columns
            has_cou = 'COU' in orders_filtered.columns
            has_cou_sub_unit = 'COU Sub Unit' in orders_filtered.columns
            has_poc_sub_region = 'POC Sub-Region' in orders_filtered.columns
            
            orders_rename_map = {}
            if order_year_col and order_year_col != 'Fiscal Year' and not has_fiscal_year:
                orders_rename_map[order_year_col] = 'Fiscal Year'
            if order_month_col and order_month_col != 'Fiscal Month' and not has_fiscal_month:
                orders_rename_map[order_month_col] = 'Fiscal Month'
            cou_col_ord = None if has_cou else find_column(orders_filtered, ['COU_', 'COU', 'cou'])
            if cou_col_ord and cou_col_ord != 'COU':
                orders_rename_map[cou_col_ord] = 'COU'
            sub_unit_col_ord = None if has_cou_sub_unit else find_column(orders_filtered, ['Sub Unit', 'sub_unit', 'sub unit'])
            if sub_unit_col_ord and sub_unit_col_ord != 'COU Sub Unit':
                orders_rename_map[sub_unit_col_ord] = 'COU Sub Unit'
            poc_country_col = None if has_poc_sub_region else find_column(orders_filtered, ['POC Country', 'poc_country', 'poc country'])
            if poc_country_col and poc_country_col != 'POC Sub-Region':
                orders_rename_map[poc_country_col] = 'POC Sub-Region'
            
            if orders_rename_map:
                orders_filtered = orders_filtered.rename(columns=orders_rename_map)
            
            # IMPORTANT: Preserve Service Group values before removing duplicates
            # If Service Group column exists with non-empty values, save them to prevent loss
            service_group_backup = None
            service_group_has_values = False
            if 'Service Group' in orders_filtered.columns:
                non_empty_before = orders_filtered['Service Group'].astype(str).str.strip().ne('').sum()
                if non_empty_before > 0:
                    # Backup Service Group values before removing duplicates
                    service_group_backup = orders_filtered['Service Group'].copy()
                    service_group_has_values = True
                    print(f"  [DEBUG] Backed up Service Group with {non_empty_before} non-empty values before removing duplicates")
            

            orders_filtered = orders_filtered.loc[:, ~orders_filtered.columns.duplicated()]

            if service_group_backup is not None and service_group_has_values:
                # Restore backed up Service Group values (even if column was removed during duplicate removal)
                orders_filtered['Service Group'] = service_group_backup
                non_empty_after = orders_filtered['Service Group'].astype(str).str.strip().ne('').sum()
                print(f"  [DEBUG] Restored Service Group with {non_empty_after} non-empty values")
            elif 'Service Group' in orders_filtered.columns:
                # Check if Service Group has any non-empty values
                non_empty_count = orders_filtered['Service Group'].astype(str).str.strip().ne('').sum()
                if non_empty_count > 0:
                    print(f"  [DEBUG] Orders Service Group: Keeping {non_empty_count} non-empty values out of {len(orders_filtered)} rows")
                    # DO NOT overwrite - keep existing values
                else:
                    print(f"  [WARNING] Orders Service Group: Column exists but all values are empty - this may cause matching issues!")
            else:
                # Only create empty Service Group column if it doesn't exist AND we didn't have a backup
                if service_group_backup is None:
                    orders_filtered['Service Group'] = ''
                    print(f"  [DEBUG] Orders Service Group: Column doesn't exist, created empty column")
                else:
                    # Restore from backup even if column was removed
                    orders_filtered['Service Group'] = service_group_backup
                    print(f"  [DEBUG] Restored Service Group from backup after duplicate removal")
            
            # Calculate New Order Forecast (1.05 multiplier) - keep row-level
            orders_filtered['New_Order_Fcst'] = pd.to_numeric(
                orders_filtered[order_amount_col], errors='coerce').fillna(0) * 1.05

            for col in dim_cols:
                if col not in orders_filtered.columns:
                    if col == 'Service Group':
                        orders_filtered[col] = ''
                    else:
                        orders_filtered[col] = None
            
            # Prepare Orders data with standardized columns (keep all rows)
            if all(col in orders_filtered.columns for col in dim_cols) and 'New_Order_Fcst' in orders_filtered.columns:
                orders_prepared = orders_filtered[dim_cols + ['New_Order_Fcst']].copy()
                orders_prepared['Source'] = 'Order Fcst'
                orders_prepared['Amount_Type'] = 'Order fcst'
                orders_prepared['Amount'] = pd.to_numeric(orders_prepared['New_Order_Fcst'], errors='coerce').fillna(0)
                print(f"  [DEBUG] Orders prepared: {len(orders_prepared)} rows, Amount sum: {orders_prepared['Amount'].sum():,.2f}")
            else:
                missing_cols = [col for col in dim_cols if col not in orders_filtered.columns]
                if 'New_Order_Fcst' not in orders_filtered.columns:
                    missing_cols.append('New_Order_Fcst')
                print(f"  [DEBUG] Orders preparation failed: missing columns {missing_cols}")
                orders_prepared = None
        else:
            orders_prepared = None
    else:
        orders_prepared = None
    
    # 1.3 Calculate TAT rates for each LM WOH row using new TAT calculation logic
    # For detailed forecast, we calculate TAT (Cons) for each row and store it
    o2re_rate_prepared = None
    nono2re_rate_prepared = None
    
    if lm_woh_detail_df is not None and len(lm_woh_detail_df) > 0:
        # Filter TAT data by Forecast Year and Month (same as merge_tat_data_and_calculate_rates)
        # Must use filtered data to get correct AvgTATRate for this forecast month
        df_tat_region_f, df_tat_table_f = filter_tat_dfs_for_forecast(df_tat_region, df_tat_table, year, month_num)
        tat_region_for_lookup = df_tat_region_f if (df_tat_region_f is not None and len(df_tat_region_f) > 0) else pd.DataFrame()
        tat_table_for_lookup = df_tat_table_f if (df_tat_table_f is not None and len(df_tat_table_f) > 0) else pd.DataFrame()
        
        # Calculate TAT (Cons) for each LM WOH row
        lm_woh_with_tat = lm_woh_detail_df.copy()
        
        # Get balance column
        balance_col = find_column(lm_woh_with_tat, ['Order Subtoal@CY budget Rate', 'Order Subtotal@CY budget Rate', 
                                                     'LM_Work_Hand_Balance', 'amount'])
        
        if balance_col:
            # Calculate TAT (Cons) for each row
            tat_cons_list = []
            for idx, row in lm_woh_with_tat.iterrows():
                # Add forecast month to row for TAT calculation
                fcst_month_col = find_column(lm_woh_with_tat, ['Fcst Month.', 'Fiscal Month', 'Month', 'Cutoff Month'])
                if fcst_month_col:
                    row['Fcst Month.'] = row.get(fcst_month_col, month_num)
                else:
                    row['Fcst Month.'] = month_num
                
                tat_cons = _lookup_tat_cons_for_row(row, tat_region_for_lookup, tat_table_for_lookup, month_num)
                tat_cons_list.append(tat_cons)
            
            lm_woh_with_tat['TAT_Cons'] = tat_cons_list
            
            # Calculate Rev fcst-tat = LM W0H Balance * TAT (Cons)
            balance_values = pd.to_numeric(lm_woh_with_tat[balance_col], errors='coerce').fillna(0)
            lm_woh_with_tat['Rev_fcst_tat'] = balance_values * pd.to_numeric(lm_woh_with_tat['TAT_Cons'], errors='coerce').fillna(0)
            
            # Split by Recognition_Group (O2RE vs NonO2RE)
            recognition_group_col = find_column(lm_woh_with_tat, ['Recognition_Group', 'WOH Group', 'woh_group'])
            
            if recognition_group_col:
                o2re_mask = lm_woh_with_tat[recognition_group_col].astype(str).str.contains('O2RE', case=False, na=False) & \
                           ~lm_woh_with_tat[recognition_group_col].astype(str).str.contains('NonO2RE', case=False, na=False)
                nono2re_mask = lm_woh_with_tat[recognition_group_col].astype(str).str.contains('NonO2RE', case=False, na=False)
                
                # Prepare O2RE TAT Rate data
                # According to DAX: TAT (Cons) = IF(ISBLANK(TAT Rate(Region)), TAT Rate(subregion), TAT Rate(Region))
                # Store TAT_Cons as Amount with Amount_Type='O2Re TAT' so it gets stored in result_df['O2Re_TAT_Rate']
                if o2re_mask.any():
                    o2re_df = lm_woh_with_tat[o2re_mask].copy()
                    if all(col in o2re_df.columns for col in dim_cols):
                        o2re_rate_prepared = o2re_df[dim_cols + ['TAT_Cons', 'Rev_fcst_tat']].copy()
                        o2re_rate_prepared['Source'] = 'LM Work On Hand'  # Use same Source as lm_woh_prepared
                        o2re_rate_prepared['Amount_Type'] = 'O2Re TAT'  # Keep this type for matching in result_df
                        # Store TAT_Cons as Amount - this will be stored in result_df['O2Re_TAT_Rate']
                        o2re_rate_prepared['Amount'] = pd.to_numeric(o2re_rate_prepared['TAT_Cons'], errors='coerce').fillna(0)
                        o2re_rate_prepared['O2Re_TAT_Rate'] = o2re_rate_prepared['TAT_Cons']  # Keep TAT_Cons for reference
                
                # Prepare NonO2RE TAT Rate data
                # According to DAX: TAT (Cons) = IF(ISBLANK(TAT Rate(Region)), TAT Rate(subregion), TAT Rate(Region))
                # Store TAT_Cons as Amount with Amount_Type='NonO2Re TAT' so it gets stored in result_df['NonO2RE_TAT_Rate']
                if nono2re_mask.any():
                    nono2re_df = lm_woh_with_tat[nono2re_mask].copy()
                    if all(col in nono2re_df.columns for col in dim_cols):
                        nono2re_rate_prepared = nono2re_df[dim_cols + ['TAT_Cons', 'Rev_fcst_tat']].copy()
                        nono2re_rate_prepared['Source'] = 'LM Work On Hand'  # Use same Source as lm_woh_prepared
                        nono2re_rate_prepared['Amount_Type'] = 'NonO2Re TAT'  # Keep this type for matching in result_df
                        # Store TAT_Cons as Amount - this will be stored in result_df['NonO2RE_TAT_Rate']
                        nono2re_rate_prepared['Amount'] = pd.to_numeric(nono2re_rate_prepared['TAT_Cons'], errors='coerce').fillna(0)
                        nono2re_rate_prepared['NonO2RE_TAT_Rate'] = nono2re_rate_prepared['TAT_Cons']  # Keep TAT_Cons for reference
    
    # 1.5 Prepare Booked Closed data (Source: "Booked closed-same month")
    booked_closed_prepared = None
    if booked_closed_detail_df is not None and len(booked_closed_detail_df) > 0:
        # Remove duplicate columns first
        booked_closed_detail_df = booked_closed_detail_df.loc[:, ~booked_closed_detail_df.columns.duplicated()]
        
        # Ensure required columns exist
        for col in dim_cols:
            if col not in booked_closed_detail_df.columns:
                booked_closed_detail_df[col] = None if col != 'Service Group' else ''
        
        if 'Booked_Closed' in booked_closed_detail_df.columns:
            # Prepare Booked Closed data with standardized columns (keep all rows)
            booked_closed_prepared = booked_closed_detail_df[dim_cols + ['Booked_Closed']].copy()
            booked_closed_prepared['Source'] = 'Booked closed-same month'
            booked_closed_prepared['Amount_Type'] = 'Booked closed same month'
            booked_closed_prepared['Amount'] = booked_closed_prepared['Booked_Closed']
    
    # 1.6 Prepare 606 new orders data (Source: "606 new orders")
    df_606_new_orders_prepared = None
    df_606_new_orders_detail = load_606_new_orders_detail_data(prev_year, month_num, service_group_mapping_df)
    if df_606_new_orders_detail is not None and len(df_606_new_orders_detail) > 0:
        # Ensure all dimension columns exist
        for col in dim_cols:
            if col not in df_606_new_orders_detail.columns:
                df_606_new_orders_detail[col] = None if col != 'Service Group' else ''
        
        # Find amount column (606 Rev accrual(final) bud Rate)
        amount_col_606 = find_column(df_606_new_orders_detail, ['606 Rev accrual(final) bud Rate', 
                                                                 '606 Rev accrual(final) bud rate',
                                                                 '606 rev accrual final bud rate', 
                                                                 'amount', 'budget rate'])
        
        if amount_col_606 and amount_col_606 in df_606_new_orders_detail.columns:
            # Prepare 606 new orders data with standardized columns (keep all rows)
            df_606_new_orders_prepared = df_606_new_orders_detail[dim_cols].copy()
            df_606_new_orders_prepared['Booked_Accrual_Same_Month'] = pd.to_numeric(
                df_606_new_orders_detail[amount_col_606], errors='coerce').fillna(0)
            df_606_new_orders_prepared['Source'] = '606 new orders'
            df_606_new_orders_prepared['Amount_Type'] = 'Booked accrual same month'
            df_606_new_orders_prepared['Amount'] = df_606_new_orders_prepared['Booked_Accrual_Same_Month']
        else:
            print("  [WARNING] Cannot find amount column in 606 new orders data")
            df_606_new_orders_prepared = None
    
    # Step 2: UNION all data sources (similar to Power BI UNION)
    # Prepare each data source with common columns: dim_cols + Amount + Source + Amount_Type
    union_cols = dim_cols + ['Amount', 'Source', 'Amount_Type']
    
    all_union_data = []
    
    # Add LM WOH data
    if lm_woh_prepared is not None and len(lm_woh_prepared) > 0:
        lm_woh_union = lm_woh_prepared[union_cols].copy()
        all_union_data.append(lm_woh_union)
    
    # Add Orders data
    if orders_prepared is not None and len(orders_prepared) > 0:
        orders_union = orders_prepared[union_cols].copy()
        all_union_data.append(orders_union)
    
    # Add O2RE Rate data
    if o2re_rate_prepared is not None and len(o2re_rate_prepared) > 0:
        o2re_rate_union = o2re_rate_prepared[union_cols].copy()
        all_union_data.append(o2re_rate_union)
    
    # Add NonO2RE Rate data
    if nono2re_rate_prepared is not None and len(nono2re_rate_prepared) > 0:
        nono2re_rate_union = nono2re_rate_prepared[union_cols].copy()
        all_union_data.append(nono2re_rate_union)
    
    # Add Booked Closed data
    if booked_closed_prepared is not None and len(booked_closed_prepared) > 0:
        booked_closed_union = booked_closed_prepared[union_cols].copy()
        all_union_data.append(booked_closed_union)
    
    # Add 606 new orders data
    if df_606_new_orders_prepared is not None and len(df_606_new_orders_prepared) > 0:
        df_606_new_orders_union = df_606_new_orders_prepared[union_cols].copy()
        all_union_data.append(df_606_new_orders_union)
    
    # Step 3: UNION all data sources
    if all_union_data:
        combined_data = pd.concat(all_union_data, ignore_index=True)
    else:
        # Create empty DataFrame if no data
        combined_data = pd.DataFrame(columns=union_cols)
    
    # Step 4: Group by dimensions and aggregate
    # Group by dim_cols + Source + Amount_Type, then sum Amount
    group_by_cols = dim_cols + ['Source', 'Amount_Type']
    group_by_cols = [col for col in group_by_cols if col in combined_data.columns]
    
    if len(combined_data) > 0 and len(group_by_cols) > 0:
        grouped_data = combined_data.groupby(group_by_cols, dropna=False)['Amount'].sum().reset_index()
        # Debug: Print Amount_Type values in grouped_data
        if 'Amount_Type' in grouped_data.columns:
            amount_types = grouped_data['Amount_Type'].unique()
            print(f"  [DEBUG] Amount_Type values in grouped_data: {list(amount_types)}")
            for at in amount_types:
                count = len(grouped_data[grouped_data['Amount_Type'] == at])
                total = grouped_data[grouped_data['Amount_Type'] == at]['Amount'].sum()
                print(f"    - {at}: {count} groups, total Amount: {total:,.2f}")
    else:
        grouped_data = pd.DataFrame(columns=group_by_cols + ['Amount'])
    
    # Step 5: Get all unique dimension combinations from all data sources
    all_unique_dims = []
    
    # Collect unique dimensions from each data source
    for df_name, df in [('lm_woh_prepared', lm_woh_prepared), 
                        ('orders_prepared', orders_prepared), 
                        ('o2re_rate_prepared', o2re_rate_prepared), 
                        ('nono2re_rate_prepared', nono2re_rate_prepared), 
                        ('booked_closed_prepared', booked_closed_prepared), 
                        ('df_606_new_orders_prepared', df_606_new_orders_prepared)]:
        if df is not None and len(df) > 0:
            # Ensure all dim_cols exist before extracting
            for col in dim_cols:
                if col not in df.columns:
                    df[col] = None if col != 'Service Group' else ''
            dims_subset = df[dim_cols].drop_duplicates()
            all_unique_dims.append(dims_subset)
            print(f"  [DEBUG] {df_name}: {len(dims_subset)} unique dimension combinations")
            if len(dims_subset) > 0:
                # Show sample Service Group values
                if 'Service Group' in dims_subset.columns:
                    sample_sg = dims_subset['Service Group'].astype(str).str.strip().ne('').sum()
                    print(f"    - Service Group: {sample_sg} non-empty values out of {len(dims_subset)}")
    
    # Combine all unique dimensions
    if all_unique_dims:
        unique_dims = pd.concat(all_unique_dims, ignore_index=True).drop_duplicates()
        print(f"  [DEBUG] Combined unique_dims: {len(unique_dims)} rows after deduplication")
        if 'Service Group' in unique_dims.columns:
            sample_sg_total = unique_dims['Service Group'].astype(str).str.strip().ne('').sum()
            print(f"    - Service Group: {sample_sg_total} non-empty values out of {len(unique_dims)}")
    elif len(grouped_data) > 0:
        unique_dims = grouped_data[dim_cols].drop_duplicates()
        print(f"  [DEBUG] Using unique_dims from grouped_data: {len(unique_dims)} rows")
    else:
        unique_dims = pd.DataFrame(columns=dim_cols)
        print(f"  [DEBUG] No unique_dims found, creating empty DataFrame")
    
    # IMPORTANT: Also add dimensions from grouped_data to ensure all combinations are included
    if len(grouped_data) > 0:
        grouped_dims = grouped_data[dim_cols].drop_duplicates()
        if len(unique_dims) > 0:
            # Combine and deduplicate
            unique_dims = pd.concat([unique_dims, grouped_dims], ignore_index=True).drop_duplicates()
            print(f"  [DEBUG] After adding grouped_data dimensions: {len(unique_dims)} unique dimension combinations")
        else:
            unique_dims = grouped_dims
            print(f"  [DEBUG] Using dimensions from grouped_data: {len(unique_dims)} rows")
    
    # Initialize results DataFrame with all unique dimensions
    result_df = unique_dims.copy()
    
    # Debug: Print data preparation status
    print(f"  [DEBUG] calculate_detailed_forecast for {month}:")
    print(f"    - lm_woh_prepared: {len(lm_woh_prepared) if lm_woh_prepared is not None else 0} rows")
    print(f"    - orders_prepared: {len(orders_prepared) if orders_prepared is not None else 0} rows")
    print(f"    - o2re_rate_prepared: {len(o2re_rate_prepared) if o2re_rate_prepared is not None else 0} rows")
    print(f"    - nono2re_rate_prepared: {len(nono2re_rate_prepared) if nono2re_rate_prepared is not None else 0} rows")
    print(f"    - booked_closed_prepared: {len(booked_closed_prepared) if booked_closed_prepared is not None else 0} rows")
    print(f"    - combined_data: {len(combined_data)} rows")
    print(f"    - grouped_data: {len(grouped_data)} rows")
    print(f"    - unique_dims: {len(unique_dims)} rows")
    print(f"    - result_df: {len(result_df)} rows")
    
    # Initialize metric columns
    if len(result_df) > 0:
        result_df['LM_Work_Hand_Balance'] = 0.0
        result_df['New_Order_Fcst'] = 0.0
        result_df['O2Re_TAT_Rate'] = 0.0
        result_df['NonO2RE_TAT_Rate'] = 0.0
        result_df['Booked_Closed'] = 0.0
        result_df['Booked_Accrual_Same_Month'] = 0.0
        
        # Separate rates from other metrics (rates need averaging, others need summing)
        if len(grouped_data) > 0:
            rates_data = grouped_data[grouped_data['Amount_Type'].isin(['O2Re TAT', 'NonO2Re TAT'])].copy()
            other_data = grouped_data[~grouped_data['Amount_Type'].isin(['O2Re TAT', 'NonO2Re TAT'])].copy()
            
            # Process rates: group by dimensions and calculate average
            if len(rates_data) > 0:
                # Filter out None/NaN from dim_cols for grouping
                valid_dim_cols = [col for col in dim_cols if col in rates_data.columns]
                if len(valid_dim_cols) > 0:
                    rates_grouped = rates_data.groupby(valid_dim_cols + ['Amount_Type'], dropna=False)['Amount'].mean().reset_index()
                    
                    for _, row in rates_grouped.iterrows():
                        # Find matching row in result_df using all dimension columns
                        mask = pd.Series(True, index=result_df.index)
                        for col in dim_cols:
                            if col in row and col in result_df.columns:
                                # Normalize both values: None/NaN -> '', then strip
                                val1_series = result_df[col].fillna('').astype(str).str.strip()
                                # Replace 'nan' string with empty string
                                val1_series = val1_series.replace('nan', '').replace('NaN', '').replace('None', '')
                                
                                val2 = str(row[col]).strip() if pd.notna(row[col]) and str(row[col]).strip() != '' else ''
                                # Also handle 'nan' string (from str(None))
                                val2 = '' if val2 == '' or val2.lower() == 'nan' or val2.lower() == 'none' else val2
                                
                                mask = mask & (val1_series == val2)
                        
                        if mask.any():
                            idx = result_df[mask].index[0]
                            amount_type = str(row.get('Amount_Type', '')).strip()
                            amount = float(row.get('Amount', 0))
                            
                            if amount_type == 'O2Re TAT':
                                result_df.at[idx, 'O2Re_TAT_Rate'] = amount
                            elif amount_type == 'NonO2Re TAT':
                                result_df.at[idx, 'NonO2RE_TAT_Rate'] = amount
            
            # Process other metrics: sum by dimensions
            if len(other_data) > 0:
                valid_dim_cols = [col for col in dim_cols if col in other_data.columns]
                if len(valid_dim_cols) > 0:
                    matched_count = 0
                    unmatched_count = 0
                    total_amount_by_type = {}
                    
                    for _, row in other_data.iterrows():
                        # Find matching row in result_df
                        mask = pd.Series(True, index=result_df.index)
                        for col in dim_cols:
                            if col in row and col in result_df.columns:
                                # Normalize both values: None/NaN -> '', then strip
                                val1_series = result_df[col].fillna('').astype(str).str.strip()
                                # Replace 'nan' string with empty string
                                val1_series = val1_series.replace('nan', '').replace('NaN', '').replace('None', '')
                                
                                val2 = str(row[col]).strip() if pd.notna(row[col]) and str(row[col]).strip() != '' else ''
                                # Also handle 'nan' string (from str(None))
                                val2 = '' if val2 == '' or val2.lower() == 'nan' or val2.lower() == 'none' else val2
                                
                                mask = mask & (val1_series == val2)
                        
                        amount_type = str(row.get('Amount_Type', '')).strip()
                        amount = float(row.get('Amount', 0))
                        
                        # Track total amounts by type for debugging
                        if amount_type not in total_amount_by_type:
                            total_amount_by_type[amount_type] = 0
                        total_amount_by_type[amount_type] += amount
                        
                        if mask.any():
                            idx = result_df[mask].index[0]
                            
                            if amount_type == 'LM Work On Hand':
                                result_df.at[idx, 'LM_Work_Hand_Balance'] += amount
                            elif amount_type == 'Order fcst':
                                result_df.at[idx, 'New_Order_Fcst'] += amount
                            elif amount_type == 'Booked closed same month':
                                result_df.at[idx, 'Booked_Closed'] += amount
                            elif amount_type == 'Booked accrual same month':
                                result_df.at[idx, 'Booked_Accrual_Same_Month'] += amount
                            
                            matched_count += 1
                        else:
                            unmatched_count += 1
                            # Debug: Print why no match found (only for first few unmatched rows)
                            if unmatched_count <= 5:
                                print(f"  [DEBUG] No match found for row {unmatched_count}: Amount_Type={amount_type}, Amount={amount:,.2f}")
                                print(f"    Row dimensions from other_data: {[(col, repr(str(row.get(col, ''))[:50])) for col in dim_cols if col in row]}")
                                if len(result_df) > 0:
                                    # Check if any row in result_df has matching dimensions (except Service Group)
                                    print(f"    Checking first 3 rows in result_df:")
                                    for i in range(min(3, len(result_df))):
                                        result_row = result_df.iloc[i]
                                        print(f"      Row {i}: {[(col, repr(str(result_row.get(col, ''))[:50])) for col in dim_cols if col in result_df.columns]}")
                                    
                                    # Try to find partial matches
                                    partial_match_cols = []
                                    for col in dim_cols:
                                        if col in row and col in result_df.columns:
                                            row_val = str(row.get(col, '')).strip()
                                            result_vals = result_df[col].astype(str).str.strip().unique()
                                            if row_val in result_vals:
                                                partial_match_cols.append(col)
                                    if partial_match_cols:
                                        print(f"    Partial matches found on columns: {partial_match_cols}")
                                    else:
                                        print(f"    No partial matches found - all dimensions differ")
                    
                    # Print summary
                    print(f"  [DEBUG] Matching summary: {matched_count} matched, {unmatched_count} unmatched")
                    print(f"  [DEBUG] Total amounts by type in other_data: {total_amount_by_type}")
                    print(f"  [DEBUG] Result_df totals after matching:")
                    print(f"    - LM_Work_Hand_Balance: {result_df['LM_Work_Hand_Balance'].sum():,.2f}")
                    print(f"    - New_Order_Fcst: {result_df['New_Order_Fcst'].sum():,.2f}")
                    print(f"    - Booked_Closed: {result_df['Booked_Closed'].sum():,.2f}")
                    print(f"    - Booked_Accrual_Same_Month: {result_df['Booked_Accrual_Same_Month'].sum():,.2f}")
                    
                    # Verify: Check if totals match
                    if 'LM Work On Hand' in total_amount_by_type:
                        expected_lm = total_amount_by_type['LM Work On Hand']
                        actual_lm = result_df['LM_Work_Hand_Balance'].sum()
                        if abs(expected_lm - actual_lm) > 0.01:
                            print(f"  [WARNING] LM_Work_Hand_Balance mismatch: expected {expected_lm:,.2f}, got {actual_lm:,.2f}")
                    
                    if 'Order fcst' in total_amount_by_type:
                        expected_orders = total_amount_by_type['Order fcst']
                        actual_orders = result_df['New_Order_Fcst'].sum()
                        if abs(expected_orders - actual_orders) > 0.01:
                            print(f"  [WARNING] New_Order_Fcst mismatch: expected {expected_orders:,.2f}, got {actual_orders:,.2f}")
                            print(f"  [WARNING] This suggests matching failed for Orders data!")
                    
                    if 'Booked closed same month' in total_amount_by_type:
                        expected_bc = total_amount_by_type['Booked closed same month']
                        actual_bc = result_df['Booked_Closed'].sum()
                        if abs(expected_bc - actual_bc) > 0.01:
                            print(f"  [WARNING] Booked_Closed mismatch: expected {expected_bc:,.2f}, got {actual_bc:,.2f}")
                    
                    if 'Booked accrual same month' in total_amount_by_type:
                        expected_accrual = total_amount_by_type['Booked accrual same month']
                        actual_accrual = result_df['Booked_Accrual_Same_Month'].sum()
                        if abs(expected_accrual - actual_accrual) > 0.01:
                            print(f"  [WARNING] Booked_Accrual_Same_Month mismatch: expected {expected_accrual:,.2f}, got {actual_accrual:,.2f}")
    else:
        # Create empty DataFrame with required columns
        result_df = pd.DataFrame(columns=dim_cols + ['LM_Work_Hand_Balance', 'New_Order_Fcst', 
                                                      'O2Re_TAT_Rate', 'NonO2RE_TAT_Rate', 'Booked_Closed',
                                                      'Booked_Accrual_Same_Month'])
    
    # Step 6: Calculate CM_Work_Hand_Balance and Revenue_Forecast for each row
    # Debug: Print values before Step 6 (rates use mean of non-zero values, not sum)
    _o2re_rates = result_df['O2Re_TAT_Rate'][result_df['O2Re_TAT_Rate'] > 0]
    _nono2re_rates = result_df['NonO2RE_TAT_Rate'][result_df['NonO2RE_TAT_Rate'] > 0]
    _o2re_avg = _o2re_rates.mean() if len(_o2re_rates) > 0 else 0
    _nono2re_avg = _nono2re_rates.mean() if len(_nono2re_rates) > 0 else 0
    print(f"  [DEBUG] Before Step 6 - result_df totals:")
    print(f"    - LM_Work_Hand_Balance: {result_df['LM_Work_Hand_Balance'].sum():,.2f}")
    print(f"    - New_Order_Fcst: {result_df['New_Order_Fcst'].sum():,.2f}")
    print(f"    - O2Re_TAT_Rate: {_o2re_avg:.4f} ({_o2re_avg*100:.2f}%)")
    print(f"    - NonO2RE_TAT_Rate: {_nono2re_avg:.4f} ({_nono2re_avg*100:.2f}%)")
    print(f"    - Booked_Closed: {result_df['Booked_Closed'].sum():,.2f}")
    print(f"    - Booked_Accrual_Same_Month: {result_df['Booked_Accrual_Same_Month'].sum():,.2f}")
    print(f"    - Sample row 0 values: LM={result_df.iloc[0]['LM_Work_Hand_Balance']:.2f}, Orders={result_df.iloc[0]['New_Order_Fcst']:.2f}, BC={result_df.iloc[0]['Booked_Closed']:.2f}")
    
    result_df['CM_Work_Hand_Balance'] = 0.0
    result_df['Revenue_Forecast'] = 0.0
    
    # First pass: Calculate revenue forecast without booked_accrual_same_month
    for idx, row in result_df.iterrows():
        # Get previous month balance for this group
        lookup_key_values = []
        for col in dim_cols:
            val = row.get(col)
            if pd.isna(val) or val == '' or val is None:
                lookup_key_values.append(None)
            else:
                lookup_key_values.append(str(val).strip())
        lookup_key = tuple(lookup_key_values)
        
        # Find previous balance
        prev_balance = row.get('LM_Work_Hand_Balance', 0)
        if lookup_key in previous_month_balances_dict:
            prev_balance = previous_month_balances_dict[lookup_key]
        
        # Ensure prev_balance is valid
        if pd.isna(prev_balance):
            prev_balance = row.get('LM_Work_Hand_Balance', 0)
        
        prev_balance = float(prev_balance)
        lm_balance = float(row.get('LM_Work_Hand_Balance', 0))
        new_order_fcst = float(row.get('New_Order_Fcst', 0))
        o2re_rate = float(row.get('O2Re_TAT_Rate', 0))
        nono2re_rate = float(row.get('NonO2RE_TAT_Rate', 0))
        booked_closed = float(row.get('Booked_Closed', 0))
        
        # Get booked_accrual_same_month for this row (from UNION data)
        booked_accrual_row = float(row.get('Booked_Accrual_Same_Month', 0))
        
        # Calculate revenue forecast based on Recognition_Group
        # According to DAX logic:
        # Rev fcst-tat = LM W0H Balance * TAT Rate (Cons)
        # Revenue Forecast(om) = Rev fcst-tat + Booked closed same month + Booked accrual same month
        recognition_group = str(row.get('Recognition_Group', '')).strip()
        if recognition_group == 'O2Re':
            # Use TAT (Cons) from o2re_rate_prepared if available, otherwise use 0
            if o2re_rate is not None and pd.notna(o2re_rate) and o2re_rate != 0:
                rate_to_use = o2re_rate
            else:
                rate_to_use = 0.0
            # Rev fcst-tat = LM W0H Balance * TAT Rate (Cons)
            rev_fcst_tat = lm_balance * rate_to_use
            # Revenue Forecast(om) = Rev fcst-tat + Booked closed same month + Booked accrual same month
            revenue_forecast = rev_fcst_tat + booked_closed + booked_accrual_row
        elif recognition_group == 'NonO2Re':
            # Use TAT (Cons) from nono2re_rate_prepared if available, otherwise use 0
            if nono2re_rate is not None and pd.notna(nono2re_rate) and nono2re_rate != 0:
                rate_to_use = nono2re_rate
            else:
                rate_to_use = 0.0
            # Rev fcst-tat = LM W0H Balance * TAT Rate (Cons)
            rev_fcst_tat = lm_balance * rate_to_use
            # Revenue Forecast(om) = Rev fcst-tat + Booked closed same month + Booked accrual same month
            revenue_forecast = rev_fcst_tat + booked_closed + booked_accrual_row
        else:
            # For unrecognized groups, use booked_closed + booked_accrual (no TAT calculation)
            revenue_forecast = booked_closed + booked_accrual_row
        
        result_df.at[idx, 'Revenue_Forecast'] = revenue_forecast
    
    # Third pass: Calculate CM_Work_Hand_Balance
    for idx, row in result_df.iterrows():
        prev_balance = row.get('LM_Work_Hand_Balance', 0)
        lookup_key_values = []
        for col in dim_cols:
            val = row.get(col)
            if pd.isna(val) or val == '' or val is None:
                lookup_key_values.append(None)
            else:
                lookup_key_values.append(str(val).strip())
        lookup_key = tuple(lookup_key_values)
        
        if lookup_key in previous_month_balances_dict:
            prev_balance = previous_month_balances_dict[lookup_key]
        
        if pd.isna(prev_balance):
            prev_balance = row.get('LM_Work_Hand_Balance', 0)
        
        prev_balance = float(prev_balance)
        revenue_forecast = float(row.get('Revenue_Forecast', 0))
        new_order_fcst = float(row.get('New_Order_Fcst', 0))
        booked_closed = float(row.get('Booked_Closed', 0))
        
        # Calculate CM Work Hand Balance: Balance - Revenue + New Orders - Booked Closed
        result_df.at[idx, 'CM_Work_Hand_Balance'] = prev_balance - revenue_forecast + new_order_fcst - booked_closed
        
        # Calculate CM Work Hand Balance: Balance - Revenue + New Orders - Booked Closed
        # Note: revenue_forecast already includes booked_closed, so we subtract booked_closed separately
        result_df.at[idx, 'CM_Work_Hand_Balance'] = prev_balance - revenue_forecast + new_order_fcst - booked_closed
    
    # Select and order columns (without Fiscal Year and Fiscal Month)
    output_cols = ['Recognition_Group', 'COU', 'COU Sub Unit', 'Service Group', 'POC Sub-Region', 
                  'LM_Work_Hand_Balance', 'CM_Work_Hand_Balance', 'New_Order_Fcst', 
                  'O2Re_TAT_Rate', 'NonO2RE_TAT_Rate', 'Booked_Closed', 'Booked_Accrual_Same_Month', 'Revenue_Forecast']
    
    # Ensure all columns exist and fill missing values
    for col in output_cols:
        if col not in result_df.columns:
            if 'Rate' in col or 'Balance' in col or 'Fcst' in col or 'Forecast' in col or 'Closed' in col or 'Accrual' in col:
                result_df[col] = 0.0
            else:
                result_df[col] = ''
    
    # Fill NaN values
    for col in output_cols:
        if col in result_df.columns:
            if 'Rate' in col or 'Balance' in col or 'Fcst' in col or 'Forecast' in col or 'Closed' in col or 'Accrual' in col:
                result_df[col] = pd.to_numeric(result_df[col], errors='coerce').fillna(0.0)
            else:
                result_df[col] = result_df[col].fillna('')
    
    result_df = result_df[output_cols].copy()
    
    # Debug: Print values after selecting columns but before rounding (rates use mean)
    _o2re_avg2 = result_df['O2Re_TAT_Rate'][result_df['O2Re_TAT_Rate'] > 0].mean() if (result_df['O2Re_TAT_Rate'] > 0).any() else 0
    _nono2re_avg2 = result_df['NonO2RE_TAT_Rate'][result_df['NonO2RE_TAT_Rate'] > 0].mean() if (result_df['NonO2RE_TAT_Rate'] > 0).any() else 0
    print(f"  [DEBUG] After selecting output_cols - result_df totals:")
    print(f"    - LM_Work_Hand_Balance: {result_df['LM_Work_Hand_Balance'].sum():,.2f}")
    print(f"    - New_Order_Fcst: {result_df['New_Order_Fcst'].sum():,.2f}")
    print(f"    - O2Re_TAT_Rate: {_o2re_avg2:.4f} ({_o2re_avg2*100:.2f}%)")
    print(f"    - NonO2RE_TAT_Rate: {_nono2re_avg2:.4f} ({_nono2re_avg2*100:.2f}%)")
    print(f"    - Booked_Closed: {result_df['Booked_Closed'].sum():,.2f}")
    print(f"    - Booked_Accrual_Same_Month: {result_df['Booked_Accrual_Same_Month'].sum():,.2f}")
    print(f"    - Sample row 0 values: LM={result_df.iloc[0]['LM_Work_Hand_Balance']:.2f}, Orders={result_df.iloc[0]['New_Order_Fcst']:.2f}, BC={result_df.iloc[0]['Booked_Closed']:.2f}")
    
    # Round numeric columns (rates use 4 decimals to preserve e.g. 13.62%)
    rate_cols = ['O2Re_TAT_Rate', 'NonO2RE_TAT_Rate']
    other_numeric_cols = ['LM_Work_Hand_Balance', 'CM_Work_Hand_Balance', 'New_Order_Fcst', 
                          'Booked_Closed', 'Booked_Accrual_Same_Month', 'Revenue_Forecast']
    for col in rate_cols:
        if col in result_df.columns:
            result_df[col] = pd.to_numeric(result_df[col], errors='coerce').fillna(0).round(4)
    for col in other_numeric_cols:
        if col in result_df.columns:
            result_df[col] = pd.to_numeric(result_df[col], errors='coerce').fillna(0).round(2)
    
    # Debug: Print values after rounding (rates use mean)
    _o2re_avg3 = result_df['O2Re_TAT_Rate'][result_df['O2Re_TAT_Rate'] > 0].mean() if (result_df['O2Re_TAT_Rate'] > 0).any() else 0
    _nono2re_avg3 = result_df['NonO2RE_TAT_Rate'][result_df['NonO2RE_TAT_Rate'] > 0].mean() if (result_df['NonO2RE_TAT_Rate'] > 0).any() else 0
    print(f"  [DEBUG] After rounding - result_df totals:")
    print(f"    - LM_Work_Hand_Balance: {result_df['LM_Work_Hand_Balance'].sum():,.2f}")
    print(f"    - New_Order_Fcst: {result_df['New_Order_Fcst'].sum():,.2f}")
    print(f"    - O2Re_TAT_Rate: {_o2re_avg3:.4f} ({_o2re_avg3*100:.2f}%)")
    print(f"    - NonO2RE_TAT_Rate: {_nono2re_avg3:.4f} ({_nono2re_avg3*100:.2f}%)")
    print(f"    - Booked_Closed: {result_df['Booked_Closed'].sum():,.2f}")
    print(f"    - Booked_Accrual_Same_Month: {result_df['Booked_Accrual_Same_Month'].sum():,.2f}")
    print(f"    - Sample row 0 values: LM={result_df.iloc[0]['LM_Work_Hand_Balance']:.2f}, Orders={result_df.iloc[0]['New_Order_Fcst']:.2f}, BC={result_df.iloc[0]['Booked_Closed']:.2f}")
    
    return result_df


def print_column_info(df, name):
    """Print column information"""
    print(f"\n{name} available columns:")
    for i, col in enumerate(df.columns[:10], 1):
        print(f"  {i}. {col}")
    if len(df.columns) > 10:
        print(f"  ... Total {len(df.columns)} columns")


def main():
    """Main function"""
    print("=" * 70)
    print("Revenue Forecast - Revenue Forecasting Model")
    print("=" * 70)

    print("\n0a. Loading lookup tables...")
    service_group_mapping_df, region_mapping_df = load_lookup_tables()
    # Get LM Work On Hand
    print("\n0. Loading LM Work On Hand starting balance...")
    balance_result = load_lm_work_on_hand_from_db(return_detail=DETAIL_OUTPUT_MODE, service_group_mapping_df=service_group_mapping_df, cutoff_date=CUTOFF_DATE)
    if isinstance(balance_result, tuple) and len(balance_result) >= 4:
        start_balance, start_balance_O2RE, start_balance_NonO2RE, lm_woh_detail_df = balance_result[:4]
    elif isinstance(balance_result, tuple) and len(balance_result) >= 3:
        start_balance, start_balance_O2RE, start_balance_NonO2RE = balance_result[:3]
        lm_woh_detail_df = pd.DataFrame()
    else:
        start_balance = balance_result
        start_balance_O2RE = start_balance
        start_balance_NonO2RE = 0.0
        lm_woh_detail_df = pd.DataFrame()

    start_balance = to_python_float(start_balance)
    start_balance_O2RE = to_python_float(start_balance_O2RE)
    start_balance_NonO2RE = to_python_float(start_balance_NonO2RE)
    print(f"[OK] Starting balance: ${start_balance:,.2f}")
    print(f"[OK] Starting balance O2RE: ${start_balance_O2RE:,.2f}")
    print(f"[OK] Starting balance NonO2RE: ${start_balance_NonO2RE:,.2f}")

    base_path = os.path.dirname(os.path.abspath(__file__))

    print("\n1. Loading data files...")
    orders_file = resolve_data_file('Net New Orders.xlsx')
    tat_file = resolve_data_file('TAT Rate.xlsx')

    # Get Net New Orders data
    df_orders = load_excel_file(orders_file)
    # Add Service Group column to Net New Orders data
    if df_orders is not None and len(df_orders) > 0:
        print("\n1a. Adding Service Group column to Net New Orders...")
        
        if DETAIL_OUTPUT_MODE:
            location_code_col = find_column(df_orders, ['location_code', 'location code', 'Location Code'])
            if location_code_col and location_code_col in df_orders.columns:
                def convert_to_text(val):
                    if pd.isna(val):
                        return ''
                    try:
                        num_val = pd.to_numeric(val, errors='coerce')
                        if pd.notna(num_val):
                            return str(int(num_val))
                        else:
                            return str(val).strip()
                    except:
                        return str(val).strip() if pd.notna(val) else ''
                df_orders[location_code_col] = df_orders[location_code_col].apply(convert_to_text)
            
            company_code_col = find_column(df_orders, ['company_code', 'company code', 'Company Code'])
            if company_code_col and company_code_col in df_orders.columns:

                def convert_to_text(val):
                    if pd.isna(val):
                        return ''
                    try:
                        num_val = pd.to_numeric(val, errors='coerce')
                        if pd.notna(num_val):
                            return str(int(num_val))
                        else:
                            return str(val).strip()
                    except:
                        return str(val).strip() if pd.notna(val) else ''
                df_orders[company_code_col] = df_orders[company_code_col].apply(convert_to_text)

            gl_service_code_col = find_column(df_orders, ['gl_service_code', 'gl service code', 'Service Line Code', 'service_line_code'])
            if gl_service_code_col and gl_service_code_col in df_orders.columns:
                df_orders[gl_service_code_col] = df_orders[gl_service_code_col].astype(str).str.replace('.0', '', regex=False).str.strip()
        
        df_orders = add_service_group_column(df_orders, service_group_mapping_df, source_column_name='gl_service_code')
        
        if 'Service Group' in df_orders.columns:
            before_filter = len(df_orders)
            df_orders = df_orders[df_orders['Service Group'].astype(str).str.strip() != 'Software'].copy()
            after_filter = len(df_orders)
            filtered_count = before_filter - after_filter
            if filtered_count > 0:
                print(f"  Filtered out {filtered_count} rows with Service Group = 'Software'")
                print(f"  Remaining rows: {after_filter}")
        
        cou_col = find_column(df_orders, ['COU_', 'COU', 'cou'])
        if cou_col:
            before_filter = len(df_orders)
            cou_values = df_orders[cou_col].astype(str).str.strip()
            exclude_mask = ~(cou_values.isin(['Advisory', 'Software', 'advisory', 'software', 'ADVISORY', 'SOFTWARE']))
            df_orders = df_orders[exclude_mask].copy()
            after_filter = len(df_orders)
            filtered_count = before_filter - after_filter
            if filtered_count > 0:
                print(f"  Filtered out {filtered_count} rows with COU_ = 'Advisory' or 'Software'")
                print(f"  Remaining rows: {after_filter}")
        else:
            print(f"  [WARNING] Cannot find COU_ column, skipping filter")
        
        if DETAIL_OUTPUT_MODE:
            poc_country_col = find_column(df_orders, ['POC Country', 'poc_country', 'poc country'])
            if poc_country_col and poc_country_col in df_orders.columns:
                if 'POC Sub-Region' not in df_orders.columns:
                    # Debug: Check region_mapping_df
                    if region_mapping_df is None:
                        print(f"  [WARNING] region_mapping_df is None, cannot perform lookup")
                    elif len(region_mapping_df) == 0:
                        print(f"  [WARNING] region_mapping_df is empty, cannot perform lookup")
                    else:
                        print(f"  [DEBUG] Region mapping table loaded: {len(region_mapping_df)} rows")
                        print(f"  [DEBUG] Region mapping table columns: {list(region_mapping_df.columns)}")
                        sample_countries = df_orders[poc_country_col].dropna().unique()[:5]
                        print(f"  [DEBUG] Sample POC Country values: {list(sample_countries)}")

                    df_orders['POC Sub-Region'] = df_orders[poc_country_col].apply(
                        lambda x: lookup_subregion_from_country(x, region_mapping_df) if pd.notna(x) and x != '' else None
                    )

                    non_empty_count = df_orders['POC Sub-Region'].notna().sum()
                    empty_count = df_orders['POC Sub-Region'].isna().sum()
                    print(f"  [DEBUG] POC Sub-Region lookup results: {non_empty_count} non-empty, {empty_count} empty")
                    if non_empty_count > 0:
                        sample_subregions = df_orders[df_orders['POC Sub-Region'].notna()]['POC Sub-Region'].unique()[:5]
                        print(f"  [DEBUG] Sample POC Sub-Region values: {list(sample_subregions)}")
                    
                    df_orders['POC Sub-Region'] = df_orders['POC Sub-Region'].fillna('').astype(str)
                    print(f"  [OK] Added POC Sub-Region column to df_orders using lookup from POC Country")
                else:
                    print(f"  [INFO] POC Sub-Region column already exists in df_orders")
            else:
                print(f"  [WARNING] POC Country column not found in df_orders, cannot add POC Sub-Region")
                print(f"  [DEBUG] Available columns in df_orders: {list(df_orders.columns)[:20]}...")
                if 'POC Sub-Region' not in df_orders.columns:
                    df_orders['POC Sub-Region'] = ''

    # Load TAT data (TAT Rate.xlsx with two sheets)
    df_tat_region, df_tat_table = load_tat_data(tat_file, service_group_mapping_df=service_group_mapping_df)
    
    if df_tat_region is None and df_tat_table is None:
        print(f"  [WARNING] TAT Rate.xlsx not found or failed to load, TAT rates will be set to 0")

    if df_orders is None:
        print("\n[ERROR] Data loading failed!")
        print("Please ensure:")
        print("  1. data/Net New Orders.xlsx exists")
        print("  2. data/TAT Rate.xlsx exists (with TAT Rate Region and TAT Rate Table sheets)")
        print("  3. All Excel files are closed")
        return

    # Display data structure
    print_column_info(df_orders, "Net New Orders")
    if df_tat_region is not None:
        print_column_info(df_tat_region, "TAT Rate Region")
    if df_tat_table is not None:
        print_column_info(df_tat_table, "TAT Rate Table")

    # Auto-detect column names for orders
    order_year_col = find_column(df_orders, ['year'])
    order_month_col = find_column(df_orders, ['month'])
    # Prefer exact column if present, otherwise fallback to keyword search
    if 'Annualized_Value_USD_Budget_Ex' in df_orders.columns:
        order_amount_col = 'Annualized_Value_USD_Budget_Ex'
    else:
        order_amount_col = find_column(df_orders, ['annualized_value_usd_budget_ex', 'annualized', 'budget', 'amount'])

    # Add Recognition_Group column to orders data
    if df_orders is not None:
        o2re_orders_group_col = find_column(df_orders, ['O2Re orders Group', 'o2re orders group', 'o2re_orders_group'])
        if o2re_orders_group_col:
            df_orders = add_recognition_group_column(df_orders, o2re_orders_group_col, 'o2re_orders_group')

    print(f"\nAuto-detected columns:")
    print(f"  Orders - Year: {order_year_col}")
    print(f"  Orders - Month: {order_month_col}")
    print(f"  Orders - Amount: {order_amount_col}")

    if not order_year_col or not order_month_col or not order_amount_col:
        print("\n[WARNING] Cannot identify orders data columns, please check file or specify column names manually")

    # Load booked closed data
    booked_closed_result = load_booked_closed_data(return_detail=DETAIL_OUTPUT_MODE, service_group_mapping_df=service_group_mapping_df)
    if isinstance(booked_closed_result, tuple) and len(booked_closed_result) == 2:
        booked_closed_data, booked_closed_detail_dict = booked_closed_result
    else:
        booked_closed_data = booked_closed_result
        booked_closed_detail_dict = None

    # Load 606 new orders data (booked accrual same month)
    booked_accrual_data = load_606_new_orders_data()

    # Generate forecast
    if DETAIL_OUTPUT_MODE:
        print("\n" + "=" * 70)
        print("2. Generating Detailed Revenue Forecast (DETAIL MODE ONLY)")
        print("=" * 70)
        results = []  # Not used in DETAIL_OUTPUT_MODE
        detailed_results = []
    else:
        print("\n" + "=" * 70)
        print("2. Generating Revenue Forecast")
        print("=" * 70)
        results = []
        detailed_results = None
    running_balance = start_balance
    running_balance_O2RE = start_balance_O2RE
    running_balance_NonO2RE = start_balance_NonO2RE
    previous_month_cm_balance = None  # Track previous month's CM_Work_Hand_Balance
    previous_month_balances_dict = {}  # Track balances per group for detailed output

    if DETAIL_OUTPUT_MODE and lm_woh_detail_df is not None and len(lm_woh_detail_df) > 0:
        if DETAIL_OUTPUT_MODE:
            cutoff_month_col = find_column(lm_woh_detail_df, ['Cut off Month', 'Cutoff Month', 'cutoff_month', 'Fiscal Month'])
            poc_region_col = find_column(lm_woh_detail_df, ['POC Region.', 'POC Sub-Region', 'poc_region', 'poc region'])
            sub_unit_col = find_column(lm_woh_detail_df, ['Sub Unit', 'sub_unit', 'COU Sub Unit'])
        else:
            cutoff_month_col = find_column(lm_woh_detail_df, ['Cut off Month', 'Cutoff Month', 'cutoff_month', 'cutoff month'])
            poc_region_col = find_column(lm_woh_detail_df, ['POC Region.', 'POC Region', 'poc_region', 'poc region'])
            sub_unit_col = find_column(lm_woh_detail_df, ['Sub Unit', 'sub_unit', 'sub unit'])
        cou_col = find_column(lm_woh_detail_df, ['COU.', 'COU', 'cou'])
        service_group_col = find_column(lm_woh_detail_df, ['Service Group', 'service_group', 'service group'])
        amount_col = find_column(lm_woh_detail_df, ['Order Subtoal@CY budget Rate', 'Order Subtotal@CY budget Rate', 
                                                   'LM_Work_Hand_Balance', 'amount', 'order subtotal budget rate'])
        
        group_cols = ['Recognition_Group']
        if cou_col:
            group_cols.append('COU')
        if sub_unit_col:
            group_cols.append('COU Sub Unit')
        if service_group_col:
            group_cols.append('Service Group')
        if poc_region_col:
            group_cols.append('POC Sub-Region')
        
        # Group by dimensions and sum balances
        if amount_col and 'Recognition_Group' in lm_woh_detail_df.columns:
            lm_woh_grouped = lm_woh_detail_df.groupby(group_cols, dropna=False)[amount_col].sum().reset_index()
            for _, row in lm_woh_grouped.iterrows():
                group_key = tuple(row[col] if pd.notna(row[col]) else None for col in group_cols)
                previous_month_balances_dict[group_key] = float(row[amount_col])

    for month in FORECAST_MONTHS:
        year, month_num = map(int, month.split('-'))
        prev_year = year - 1

        if previous_month_cm_balance is None:
            lm_work_hand_balance = start_balance
        else:
            lm_work_hand_balance = previous_month_cm_balance
        
        # Update running_balance to start from this month's LM_Work_Hand_Balance
        running_balance = lm_work_hand_balance

        if previous_month_cm_balance is not None and (running_balance_O2RE + running_balance_NonO2RE) > 0:
            o2re_proportion = running_balance_O2RE / (running_balance_O2RE + running_balance_NonO2RE)
            running_balance_O2RE = running_balance * o2re_proportion
            running_balance_NonO2RE = running_balance * (1 - o2re_proportion)

        print(f"\n--- {month} ---")

        # 1. Calculate new order forecast (use prior year's same month)
        try:
            if order_year_col and order_month_col:
                # Normalize month to integer for robust comparison
                month_series = pd.to_numeric(df_orders[order_month_col], errors='coerce')
                orders_filtered = df_orders[
                    (pd.to_numeric(df_orders[order_year_col], errors='coerce') == prev_year) &
                    (month_series == month_num)
                    ]
                if DETAIL_OUTPUT_MODE:
                    orders_filtered = orders_filtered.copy()
            else:
                orders_filtered = df_orders.copy() if DETAIL_OUTPUT_MODE else df_orders

            # DETAIL_OUTPUT_MODE: Additional processing for pipeline mode
            if DETAIL_OUTPUT_MODE:
                # Ensure Year and Month columns are treated as categorical/string for consistency
                if order_year_col and order_year_col in orders_filtered.columns:
                    orders_filtered[order_year_col] = orders_filtered[order_year_col].astype(str).str.replace('.0', '', regex=False).str.strip()
                if order_month_col and order_month_col in orders_filtered.columns:
                    orders_filtered[order_month_col] = orders_filtered[order_month_col].astype(str).str.replace('.0', '', regex=False).str.strip()

            # Apply business filters if the columns exist to better match Power BI
            service_group_col = find_column(orders_filtered, ['service group'])
            billing_group_col = find_column(orders_filtered, ['billing type (groups)', 'billing type'])
            if service_group_col:
                orders_filtered = orders_filtered[
                    orders_filtered[service_group_col] != 'Ongoing Certification Services']
            if billing_group_col:
                orders_filtered = orders_filtered[orders_filtered[billing_group_col].astype(str).str.upper() == 'OM']

            if order_amount_col:
                # Coerce to numeric to avoid text/locale issues, then sum
                amount_series = pd.to_numeric(orders_filtered[order_amount_col], errors='coerce').fillna(0)
                base_sum = to_python_float(amount_series.sum())
                new_order_fcst = to_python_float(base_sum * 1.05)

                # Additional group-by on O2Re orders Group
                group_col = find_column(orders_filtered, ['o2re orders group', 'o2re'])
                if group_col:
                    o2re_series = orders_filtered[group_col].astype(str)
                    mask_non = o2re_series.str.contains('NonO2Re', case=False, na=False)
                    mask_o2re = o2re_series.str.contains('O2Re', case=False, na=False) & ~mask_non

                    base_sum_NonO2Re = pd.to_numeric(
                        orders_filtered.loc[mask_non, order_amount_col], errors='coerce'
                    ).fillna(0).sum()
                    base_sum_O2Re = pd.to_numeric(
                        orders_filtered.loc[mask_o2re, order_amount_col], errors='coerce'
                    ).fillna(0).sum()

                    new_order_fcst_NonO2Re = base_sum_NonO2Re * 1.05
                    new_order_fcst_O2Re = base_sum_O2Re * 1.05
                else:
                    base_sum_NonO2Re = 0
                    base_sum_O2Re = 0
                    new_order_fcst_NonO2Re = 0
                    new_order_fcst_O2Re = 0

                # Diagnostics to reconcile with Power BI if needed
                try:
                    print(
                        f"  Orders filter -> prev_year={prev_year}, month={month_num}, rows={len(orders_filtered)}, "
                        f"base_sum={base_sum:,.2f}, base_sum_NonO2Re={base_sum_NonO2Re:,.2f}, base_sum_O2Re={base_sum_O2Re:,.2f}")
                except Exception:
                    pass
            else:
                new_order_fcst = 0
                print("  [WARNING] Cannot find amount column")
        except Exception as e:
            print(f"  [WARNING] Error calculating new order forecast: {e}")
            new_order_fcst = 0

        # 2a. Calculate turnover_rate (O2RE) and non_o2re_turnover_rate (NonO2RE)
        # By merging df_tat_region and df_tat_table data matched with lm_woh_detail_df
        # Then calculating average of Avg Rate ALL by Type
        try:
            if lm_woh_detail_df is not None and len(lm_woh_detail_df) > 0:
                # Convert Month and Fiscal Month columns to string if they exist
                month_col = find_column(lm_woh_detail_df, ['Month', 'month', 'Fiscal Month', 'fiscal_month'])
                if month_col:
                    # Convert to string, removing decimal points
                    lm_woh_detail_df[month_col] = lm_woh_detail_df[month_col].astype(str).str.replace('.0', '', regex=False).str.replace('.00000', '', regex=False).str.strip()
                
                fiscal_month_col = find_column(lm_woh_detail_df, ['Fiscal Month', 'Fiscal Month Cut off Month (groups)'])
                if fiscal_month_col:
                    lm_woh_detail_df[fiscal_month_col] = lm_woh_detail_df[fiscal_month_col].astype(str).str.replace('.0', '', regex=False).str.replace('.00000', '', regex=False).str.strip()
                
                # Calculate turnover rates using simple average (like PowerBI)
                turnover_rate, non_o2re_turnover_rate = merge_tat_data_and_calculate_rates(
                    lm_woh_detail_df, df_tat_region, df_tat_table, year, month_num,
                    region_mapping_df=region_mapping_df
                )
            else:
                turnover_rate = 0.0
                non_o2re_turnover_rate = 0.0
                print("  [WARNING] LM WOH detail data not available, TAT rates set to 0")
        except Exception as e:
            print(f"  [WARNING] Error calculating TAT rates: {e}")
            import traceback
            traceback.print_exc()
            turnover_rate = 0.0
            non_o2re_turnover_rate = 0.0

        # 2b. NonO2RE turnover rate is calculated above

        # 3a. Get Booked Closed from data
        booked_closed_raw = booked_closed_data.get(month, 0)
        booked_closed = to_python_float(booked_closed_raw)

        # 3b. Get Booked Accrual Same Month from 606 new orders data
        booked_accrual_same_month_raw = booked_accrual_data.get(month, 0)
        booked_accrual_same_month = to_python_float(booked_accrual_same_month_raw)

        # Ensure all intermediate values are pure Python floats
        running_balance = to_python_float(running_balance)
        running_balance_O2RE = to_python_float(running_balance_O2RE)
        running_balance_NonO2RE = to_python_float(running_balance_NonO2RE)

        new_order_fcst = to_python_float(new_order_fcst)
        new_order_fcst_O2Re = to_python_float(locals().get('new_order_fcst_O2Re', 0))
        new_order_fcst_NonO2Re = to_python_float(locals().get('new_order_fcst_NonO2Re', 0))

        turnover_rate = to_python_float(turnover_rate)
        non_o2re_turnover_rate = to_python_float(non_o2re_turnover_rate)

        # 4. Calculate revenue forecast using turnover_rate and non_o2re_turnover_rate
        # Revenue Forecast = (running_balance_O2RE * turnover_rate + booked_accrual_same_month) + 
        #                    (running_balance_NonO2RE * non_o2re_turnover_rate + booked_closed)
        revenue_forecast = (running_balance_O2RE * turnover_rate + booked_accrual_same_month) + \
                          (running_balance_NonO2RE * non_o2re_turnover_rate + booked_closed)
        revenue_forecast = to_python_float(revenue_forecast)
        
        # Calculate O2RE and NonO2RE Revenue Fcst TAT for display
        O2RE_Revenue_Fcst_TAT = running_balance_O2RE * turnover_rate
        nonO2RE_Revenue_Fcst_TAT = running_balance_NonO2RE * non_o2re_turnover_rate

        # 5. Update balance using simplified formula: Balance = Balance - Revenue + New Orders - Booked Closed
        running_balance = running_balance - revenue_forecast + new_order_fcst - booked_closed
        
        # Ensure revenue portions are pure Python floats
        O2RE_Revenue_Fcst_TAT = to_python_float(O2RE_Revenue_Fcst_TAT)
        nonO2RE_Revenue_Fcst_TAT = to_python_float(nonO2RE_Revenue_Fcst_TAT)
        
        # Update balances after revenue recognition
        running_balance_O2RE = running_balance_O2RE - O2RE_Revenue_Fcst_TAT
        running_balance_NonO2RE = running_balance_NonO2RE - nonO2RE_Revenue_Fcst_TAT
        
        # Distribute new orders by O2RE/NonO2RE split from orders data (like PowerBI)
        # Previously used balance proportion, which caused NonO2RE to collapse to 0 because
        # NonO2RE has higher TAT rate and depletes faster, so it got fewer new orders.
        # Using actual order mix preserves accuracy across forecast months.
        order_split_total = new_order_fcst_O2Re + new_order_fcst_NonO2Re
        if order_split_total > 0:
            order_o2re_ratio = new_order_fcst_O2Re / order_split_total
            order_nono2re_ratio = new_order_fcst_NonO2Re / order_split_total
            running_balance_O2RE = running_balance_O2RE + new_order_fcst * order_o2re_ratio
            running_balance_NonO2RE = running_balance_NonO2RE + new_order_fcst * order_nono2re_ratio
        else:
            # Fallback when O2RE/NonO2RE split not available: use balance proportion
            total_balance_after_revenue = running_balance_O2RE + running_balance_NonO2RE
            if total_balance_after_revenue > 0:
                o2re_proportion = running_balance_O2RE / total_balance_after_revenue
                running_balance_O2RE = running_balance_O2RE + new_order_fcst * o2re_proportion
                running_balance_NonO2RE = running_balance - running_balance_O2RE
                if running_balance_NonO2RE < 0:
                    running_balance_NonO2RE = 0.0
                    running_balance_O2RE = running_balance
            else:
                running_balance_O2RE = running_balance_O2RE + new_order_fcst * 0.5
                running_balance_NonO2RE = running_balance_NonO2RE + new_order_fcst * 0.5

        # Save results
        # LM_Work_Hand_Balance: First month uses start_balance, subsequent months use previous month's CM_Work_Hand_Balance
        # CM_Work_Hand_Balance: Updated balance after revenue and new orders
        result = {
            'Period': month,
            'LM_Work_Hand_Balance': round(lm_work_hand_balance, 2),
            'CM_Work_Hand_Balance': round(running_balance, 2),  # Updated balance
            'New_Order_Fcst': round(new_order_fcst, 2),
            'O2Re_TAT_Rate': round(turnover_rate, 4) if turnover_rate else 0,
            'NonO2RE_TAT_Rate': round(non_o2re_turnover_rate, 4) if non_o2re_turnover_rate else 0,
            'O2RE_Revenue_Fcst-TAT': round(O2RE_Revenue_Fcst_TAT, 2),
            'NonO2RE_Revenue_Fcst-TAT': round(nonO2RE_Revenue_Fcst_TAT, 2),
            'Booked_Closed': booked_closed,
            'Booked_Accrual_Same_Month': round(booked_accrual_same_month, 2),
            'Revenue_Forecast': round(revenue_forecast, 2)
        }
        results.append(result)

        # Update previous_month_cm_balance for next iteration
        previous_month_cm_balance = running_balance

        # Display results - use to_python_float for extra safety
        print(f"  LM Work Hand Balance (Starting): ${to_python_float(lm_work_hand_balance):,.2f}")
        print(f"  CM Work Hand Balance (Updated): ${to_python_float(running_balance):,.2f}")
        print(f"  New Order Fcst: ${to_python_float(new_order_fcst):,.2f}")
        print(f"  O2Re TAT Rate: {to_python_float(turnover_rate):.4f}")
        print(f"  NonO2RE TAT Rate: {to_python_float(non_o2re_turnover_rate):.4f}")
        print(f"  O2RE Revenue Portion: ${to_python_float(O2RE_Revenue_Fcst_TAT):,.2f}")
        print(f"  NonO2RE Revenue Portion: ${to_python_float(nonO2RE_Revenue_Fcst_TAT):,.2f}")
        print(f"  Booked Closed: ${to_python_float(booked_closed):,.2f}")
        print(f"  Booked Accrual Same Month: ${to_python_float(booked_accrual_same_month):,.2f}")
        print(f"  -> Revenue Forecast: ${to_python_float(revenue_forecast):,.2f}")
        # Debug: breakdown for PowerBI comparison (Revenue Forecast(om) = Rev fcst-tat + Booked closed + Booked accrual)
        rev_fcst_tat_total = O2RE_Revenue_Fcst_TAT + nonO2RE_Revenue_Fcst_TAT
        print(f"  [DEBUG] Rev fcst-tat total: ${rev_fcst_tat_total:,.2f} | O2RE+NonO2RE TAT: ${O2RE_Revenue_Fcst_TAT:,.2f}+${nonO2RE_Revenue_Fcst_TAT:,.2f}")
        
        # Calculate detailed forecast if enabled
        if DETAIL_OUTPUT_MODE:
            try:
                booked_closed_detail_df = booked_closed_detail_dict.get(month) if booked_closed_detail_dict else None
                
                detail_df = calculate_detailed_forecast(
                    month, year, month_num, prev_year,
                    lm_woh_detail_df, df_orders, df_tat_region, df_tat_table,
                    order_year_col, order_month_col, order_amount_col,
                    booked_closed_detail_df, previous_month_balances_dict,
                    booked_accrual_same_month=booked_accrual_same_month,
                    service_group_mapping_df=service_group_mapping_df,
                    region_mapping_df=region_mapping_df
                )
                
                if detail_df is not None and len(detail_df) > 0:
                    # Update previous_month_balances_dict for next iteration
                    # Use key without Fiscal Year and Fiscal Month
                    lookup_key_cols = ['Recognition_Group', 'COU', 'COU Sub Unit', 'Service Group', 'POC Sub-Region']
                    lookup_key_cols = [col for col in lookup_key_cols if col in detail_df.columns]
                    
                    for _, row in detail_df.iterrows():
                        # Create key without Fiscal Year/Month
                        group_key_values = []
                        for col in lookup_key_cols:
                            val = row.get(col)
                            if pd.isna(val) or val == '' or val is None:
                                group_key_values.append(None)
                            else:
                                group_key_values.append(str(val).strip())
                        group_key = tuple(group_key_values)
                        previous_month_balances_dict[group_key] = float(row['CM_Work_Hand_Balance'])
                    
                    detailed_results.append(detail_df)
                    print(f"  [OK] Generated detailed forecast: {len(detail_df)} rows")
            except Exception as e:
                print(f"  [WARNING] Error generating detailed forecast: {e}")
                import traceback
                traceback.print_exc()

    # Output results
    print("\n" + "=" * 70)
    if DETAIL_OUTPUT_MODE:
        print("3. Forecast Summary (Aggregated)")
    else:
        print("3. Forecast Summary")
    print("=" * 70)

    df_results = pd.DataFrame(results)
    print(df_results.to_string(index=False))
    # Note: PowerBI "Total Revenue Forecast" (e.g. 109.2M) is typically for one month; compare with same period
    if len(results) > 1:
        total_rev = sum(r.get('Revenue_Forecast', 0) for r in results)
        print(f"\n  [INFO] Total Revenue Forecast (all {len(results)} months): ${total_rev:,.2f}")

    # Save results
    try:
        # Generate timestamp for output filename
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        
        if DETAIL_OUTPUT_MODE:
            # DETAIL_OUTPUT_MODE: Save detailed results only
            if detailed_results:
                output_file = os.path.join(base_path, f'forecast_report_detail_{timestamp}.xlsx')
            else:
                output_file = os.path.join(base_path, f'forecast_report_detail_{timestamp}.xlsx')
        else:
            # Non-DETAIL_OUTPUT_MODE: Save summary results
            output_file = os.path.join(base_path, f'forecast_report_summary_{timestamp}.xlsx')
            with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                df_results.to_excel(writer, sheet_name='Summary', index=False)
            print(f"\n[OK] Summary results saved to: forecast_report_summary_{timestamp}.xlsx")
        
        # Save detailed results to separate file
        if DETAIL_OUTPUT_MODE and detailed_results:
            print("\n" + "=" * 70)
            print("3. Saving Detailed Forecast Output")
            print("=" * 70)
            
            if detailed_results:
                # Combine all detailed results
                df_detailed = pd.concat(detailed_results, ignore_index=True)
                output_cols = ['Recognition_Group', 'COU', 'COU Sub Unit', 'Service Group', 'POC Sub-Region', 
                              'LM_Work_Hand_Balance', 'CM_Work_Hand_Balance', 'New_Order_Fcst', 
                              'O2Re_TAT_Rate', 'NonO2RE_TAT_Rate', 'Booked_Closed', 'Booked_Accrual_Same_Month', 'Revenue_Forecast']
                
                # Debug: Print column names before processing
                print(f"  [DEBUG] df_detailed columns before processing: {list(df_detailed.columns)}")
                print(f"  [DEBUG] Expected output_cols: {output_cols}")
                
                # Remove Fiscal Year and Fiscal Month if they exist
                if 'Fiscal Year' in df_detailed.columns:
                    df_detailed = df_detailed.drop(columns=['Fiscal Year'])
                if 'Fiscal Month' in df_detailed.columns:
                    df_detailed = df_detailed.drop(columns=['Fiscal Month'])
                
                # Debug: Print totals before processing
                if 'LM_Work_Hand_Balance' in df_detailed.columns:
                    print(f"  [DEBUG] Before processing - df_detailed totals:")
                    print(f"    - LM_Work_Hand_Balance: {df_detailed['LM_Work_Hand_Balance'].sum():,.2f}")
                    print(f"    - New_Order_Fcst: {df_detailed['New_Order_Fcst'].sum():,.2f}")
                    print(f"    - Booked_Closed: {df_detailed['Booked_Closed'].sum():,.2f}")
                    print(f"    - Booked_Accrual_Same_Month: {df_detailed['Booked_Accrual_Same_Month'].sum():,.2f}")
                
                # Ensure all columns exist and fill missing values
                for col in output_cols:
                    if col not in df_detailed.columns:
                        if 'Rate' in col or 'Balance' in col or 'Fcst' in col or 'Forecast' in col or 'Closed' in col or 'Accrual' in col:
                            df_detailed[col] = 0.0
                        else:
                            df_detailed[col] = ''
                
                # Fill NaN values
                for col in output_cols:
                    if col in df_detailed.columns:
                        if 'Rate' in col or 'Balance' in col or 'Fcst' in col or 'Forecast' in col or 'Closed' in col or 'Accrual' in col:
                            df_detailed[col] = pd.to_numeric(df_detailed[col], errors='coerce').fillna(0.0)
                        else:
                            df_detailed[col] = df_detailed[col].fillna('')
                
                # Select columns in the correct order
                df_detailed = df_detailed[output_cols].copy()
                
                # Debug: Print totals after selecting columns
                print(f"  [DEBUG] After selecting columns - df_detailed totals:")
                print(f"    - LM_Work_Hand_Balance: {df_detailed['LM_Work_Hand_Balance'].sum():,.2f}")
                print(f"    - New_Order_Fcst: {df_detailed['New_Order_Fcst'].sum():,.2f}")
                print(f"    - Booked_Closed: {df_detailed['Booked_Closed'].sum():,.2f}")
                print(f"    - Booked_Accrual_Same_Month: {df_detailed['Booked_Accrual_Same_Month'].sum():,.2f}")
                
                # Round numeric columns
                numeric_cols = ['LM_Work_Hand_Balance', 'CM_Work_Hand_Balance', 'New_Order_Fcst', 
                               'O2Re_TAT_Rate', 'NonO2RE_TAT_Rate', 'Booked_Closed', 'Booked_Accrual_Same_Month', 'Revenue_Forecast']
                for col in numeric_cols:
                    if col in df_detailed.columns:
                        df_detailed[col] = pd.to_numeric(df_detailed[col], errors='coerce').fillna(0.0).round(2)
                
                # Debug: Print totals after rounding
                print(f"  [DEBUG] After rounding - df_detailed totals:")
                print(f"    - LM_Work_Hand_Balance: {df_detailed['LM_Work_Hand_Balance'].sum():,.2f}")
                print(f"    - New_Order_Fcst: {df_detailed['New_Order_Fcst'].sum():,.2f}")
                print(f"    - Booked_Closed: {df_detailed['Booked_Closed'].sum():,.2f}")
                print(f"    - Booked_Accrual_Same_Month: {df_detailed['Booked_Accrual_Same_Month'].sum():,.2f}")
                
                # Save to separate file
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                detail_output_file = os.path.join(base_path, f'forecast_report_detail_{timestamp}.xlsx')
                with pd.ExcelWriter(detail_output_file, engine='openpyxl') as writer:
                    df_detailed.to_excel(writer, sheet_name='Detailed', index=False)
                    print(f"[OK] Detailed forecast saved: {len(df_detailed)} rows")
                    
                    # Also save by month
                    for i, (month, detail_df) in enumerate(zip(FORECAST_MONTHS, detailed_results)):
                        if detail_df is not None and len(detail_df) > 0:
                            # Ensure columns are in the correct order for each month
                            month_df = detail_df.copy()
                            
                            # Remove Fiscal Year and Fiscal Month if they exist
                            if 'Fiscal Year' in month_df.columns:
                                month_df = month_df.drop(columns=['Fiscal Year'])
                            if 'Fiscal Month' in month_df.columns:
                                month_df = month_df.drop(columns=['Fiscal Month'])
                            
                            # Ensure all columns exist
                            for col in output_cols:
                                if col not in month_df.columns:
                                    if 'Rate' in col or 'Balance' in col or 'Fcst' in col or 'Forecast' in col or 'Closed' in col or 'Accrual' in col:
                                        month_df[col] = 0.0
                                    else:
                                        month_df[col] = ''
                            
                            # Fill NaN values
                            for col in output_cols:
                                if col in month_df.columns:
                                    if 'Rate' in col or 'Balance' in col or 'Fcst' in col or 'Forecast' in col or 'Closed' in col or 'Accrual' in col:
                                        month_df[col] = pd.to_numeric(month_df[col], errors='coerce').fillna(0.0)
                                    else:
                                        month_df[col] = month_df[col].fillna('')
                            
                            month_df = month_df[output_cols].copy()
                            
                            # Round numeric columns
                            numeric_cols = ['LM_Work_Hand_Balance', 'CM_Work_Hand_Balance', 'New_Order_Fcst', 
                                           'O2Re_TAT_Rate', 'NonO2RE_TAT_Rate', 'Booked_Closed', 'Booked_Accrual_Same_Month', 'Revenue_Forecast']
                            for col in numeric_cols:
                                if col in month_df.columns:
                                    month_df[col] = pd.to_numeric(month_df[col], errors='coerce').fillna(0.0).round(2)
                            
                            sheet_name = f"Detail_{month.replace('-', '_')}"
                            if len(sheet_name) > 31:
                                sheet_name = sheet_name[:31]
                            month_df.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    print(f"[OK] Detailed results saved to: forecast_report_detail_{timestamp}.xlsx")
            else:
                print("[WARNING] No detailed results to save")
    except Exception as e:
        print(f"\n[WARNING] Error saving Excel: {e}")
        csv_file = os.path.join(base_path, 'revenue_forecast_output.csv')
        df_results.to_csv(csv_file, index=False)
        print(f"  Saved as CSV: revenue_forecast_output.csv")

    print("\nDone!")
    return df_results

def test_turnover_rate_calculation():
    """
    Standalone test function for turnover_rate calculation.
    Usage: Set TEST_TURNOVER_RATE_ONLY = True at the top of the file to run only this function.
    """
    print("=" * 80)
    print("TESTING TURNOVER RATE CALCULATION ONLY")
    print("=" * 80)
    
    try:
        print("\n[1/4] Loading TAT data...")
        tat_file_path = resolve_data_file('TAT Rate.xlsx')
        df_tat_region, df_tat_table = load_tat_data(tat_file_path)
        if df_tat_region is None and df_tat_table is None:
            print("  [ERROR] Failed to load TAT data")
            return
        
        print(f"  [OK] df_tat_region: {len(df_tat_region) if df_tat_region is not None else 0} rows")
        print(f"  [OK] df_tat_table: {len(df_tat_table) if df_tat_table is not None else 0} rows")
        
        # Check KeyMatch columns in TAT data
        if df_tat_region is not None:
            print(f"  df_tat_region columns: {list(df_tat_region.columns)}")
            if 'KeyMatch(region)' in df_tat_region.columns:
                print(f"  KeyMatch(region) sample values: {df_tat_region['KeyMatch(region)'].head(3).tolist()}")
            if 'Avg Rate(Region)' in df_tat_region.columns:
                print(f"  Avg Rate(Region) sample values: {df_tat_region['Avg Rate(Region)'].head(3).tolist()}")
        
        if df_tat_table is not None:
            print(f"  df_tat_table columns: {list(df_tat_table.columns)}")
            if 'KeyMatch(subregion)' in df_tat_table.columns:
                print(f"  KeyMatch(subregion) sample values: {df_tat_table['KeyMatch(subregion)'].head(3).tolist()}")
            if 'Avg Rate' in df_tat_table.columns:
                print(f"  Avg Rate sample values: {df_tat_table['Avg Rate'].head(3).tolist()}")
        
        # Load LM WOH detail data
        print("\n[2/4] Loading LM Work On Hand detail data...")
        # Use CUTOFF_DATE from configuration (defined at top of file)
        lm_woh_result = load_lm_work_on_hand_from_db(return_detail=True, cutoff_date=CUTOFF_DATE)
        
        # load_lm_work_on_hand_from_db returns a tuple: (total, total_o2re, total_nono2re, detail_df)
        if isinstance(lm_woh_result, tuple) and len(lm_woh_result) == 4:
            total, total_o2re, total_nono2re, lm_woh_detail_df = lm_woh_result
            print(f"  [OK] Loaded totals: Total={total:,.2f}, O2RE={total_o2re:,.2f}, NonO2RE={total_nono2re:,.2f}")
        else:
            lm_woh_detail_df = lm_woh_result
        
        if lm_woh_detail_df is None or (isinstance(lm_woh_detail_df, pd.DataFrame) and len(lm_woh_detail_df) == 0):
            print("  [ERROR] Failed to load LM WOH detail data")
            return
        
        if not isinstance(lm_woh_detail_df, pd.DataFrame):
            print(f"  [ERROR] lm_woh_detail_df is not a DataFrame: {type(lm_woh_detail_df)}")
            return
        
        print(f"  [OK] lm_woh_detail_df: {len(lm_woh_detail_df)} rows")
        print(f"  lm_woh_detail_df columns: {list(lm_woh_detail_df.columns)}")
        
        if len(lm_woh_detail_df) < 10:
            print(f"  [WARNING] lm_woh_detail_df has very few rows ({len(lm_woh_detail_df)}), this may cause matching issues")
        
        # Check KeyMatch columns in lm_woh_detail_df
        keymatch_region_col = find_column(lm_woh_detail_df, ['KeyMatch(region)', 'keymatch(region)'])
        keymatch_subregion_col = find_column(lm_woh_detail_df, ['KeyMatch(subregion)', 'keymatch(subregion)'])
        
        if keymatch_region_col:
            print(f"  KeyMatch(region) column found: {keymatch_region_col}")
            unique_region = lm_woh_detail_df[keymatch_region_col].dropna().unique()
            print(f"  KeyMatch(region) unique count: {len(unique_region)}")
            print(f"  KeyMatch(region) sample values: {unique_region[:5].tolist()}")
        else:
            print("  [WARNING] KeyMatch(region) column not found")
            # Try to find KeyMatch column (without region/subregion suffix)
            keymatch_col = find_column(lm_woh_detail_df, ['KeyMatch', 'keymatch'])
            if keymatch_col:
                print(f"  Found KeyMatch column (without suffix): {keymatch_col}")
        
        if keymatch_subregion_col:
            print(f"  KeyMatch(subregion) column found: {keymatch_subregion_col}")
            unique_subregion = lm_woh_detail_df[keymatch_subregion_col].dropna().unique()
            print(f"  KeyMatch(subregion) unique count: {len(unique_subregion)}")
            print(f"  KeyMatch(subregion) sample values: {unique_subregion[:5].tolist()}")
        else:
            print("  [WARNING] KeyMatch(subregion) column not found")
            # Try to find KeyMatch column (without region/subregion suffix)
            keymatch_col = find_column(lm_woh_detail_df, ['KeyMatch', 'keymatch'])
            if keymatch_col:
                print(f"  Found KeyMatch column (without suffix): {keymatch_col}")
        
        # Convert Month and Fiscal Month columns to string
        print("\n[3/4] Converting Month and Fiscal Month columns to string...")
        month_col = find_column(lm_woh_detail_df, ['Month', 'month', 'Fiscal Month', 'fiscal_month'])
        if month_col:
            lm_woh_detail_df[month_col] = lm_woh_detail_df[month_col].astype(str).str.replace('.0', '', regex=False).str.replace('.00000', '', regex=False).str.strip()
            print(f"  [OK] Converted {month_col} to string")
        
        fiscal_month_col = find_column(lm_woh_detail_df, ['Fiscal Month', 'Fiscal Month Cut off Month (groups)'])
        if fiscal_month_col:
            lm_woh_detail_df[fiscal_month_col] = lm_woh_detail_df[fiscal_month_col].astype(str).str.replace('.0', '', regex=False).str.replace('.00000', '', regex=False).str.strip()
            print(f"  [OK] Converted {fiscal_month_col} to string")
        
        # Service Line Code is string type (not int/decimal): ensure string and normalize display
        if 'Service Line Code' in lm_woh_detail_df.columns:
            def _slc_str_only(val):
                if pd.isna(val):
                    return ''
                s = str(val).strip()
                if '.' in s:
                    s = s.rstrip('0').rstrip('.')
                return s
            lm_woh_detail_df['Service Line Code'] = lm_woh_detail_df['Service Line Code'].astype(str).apply(_slc_str_only)
            print(f"  [OK] Service Line Code kept as string type (normalized)")
        
        _, region_mapping_df = load_lookup_tables()
        year = 2026
        month_num = 1
        print("\n[4/4] Calculating turnover rates...")
        print(f"  Forecast: {year}-{month_num:02d}")
        print(f"  Looking for TAT data: year={year} or {year-1}, month={month_num}")
        turnover_rate, non_o2re_turnover_rate = merge_tat_data_and_calculate_rates(
            lm_woh_detail_df, df_tat_region, df_tat_table, year, month_num,
            region_mapping_df=region_mapping_df
        )
        print("\n" + "=" * 80)
        print("RESULTS (forecast):")
        print("=" * 80)
        print(f"  O2RE Turnover Rate: {turnover_rate:.4f} ({turnover_rate*100:.2f}%)")
        print(f"  NonO2RE Turnover Rate: {non_o2re_turnover_rate:.4f} ({non_o2re_turnover_rate*100:.2f}%)")
        print("=" * 80)
        return turnover_rate, non_o2re_turnover_rate
        
    except Exception as e:
        print(f"\n[ERROR] Exception in test_turnover_rate_calculation: {e}")
        import traceback
        traceback.print_exc()
        return None, None

# Set this to True to run only the turnover rate test function
TEST_TURNOVER_RATE_ONLY = False

if __name__ == "__main__":
    if TEST_TURNOVER_RATE_ONLY:
        result = test_turnover_rate_calculation()
    else:
        result = main()

