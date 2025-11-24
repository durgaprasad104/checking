"""
Streamlit App: Link Checker - TXT vs Excel
Checks if links from a .txt file are present in an Excel file.
"""

import streamlit as st
import pandas as pd
import io
from typing import List, Dict, Tuple, Set
import re


# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def load_excel(file) -> Dict[str, pd.DataFrame]:
    """
    Load an Excel file and return a dictionary of sheet_name -> DataFrame.
    
    Args:
        file: Uploaded file object from Streamlit
        
    Returns:
        Dictionary mapping sheet names to DataFrames
    """
    try:
        # Read all sheets from Excel
        excel_data = pd.read_excel(file, sheet_name=None, engine='openpyxl')
        return excel_data
    except Exception as e:
        st.error(f"Error loading Excel file: {str(e)}")
        return {}


def detect_level_column(df: pd.DataFrame) -> str:
    """
    Detect if there's a 'Level' column or similar in the DataFrame.
    
    Args:
        df: DataFrame to check
        
    Returns:
        Column name if found, None otherwise
    """
    # Check for exact match first
    if 'Level' in df.columns:
        return 'Level'
    
    # Check for case-insensitive match
    for col in df.columns:
        if col.lower() == 'level':
            return col
    
    return None


def filter_by_level(df: pd.DataFrame, level_column: str, selected_levels: List[str], unique_levels: List[str] = None) -> pd.DataFrame:
    """
    Filter DataFrame by selected levels. Handles 'UG' and 'PG' shortcuts.
    
    Args:
        df: DataFrame to filter
        level_column: Name of the level column
        selected_levels: List of level values to keep (e.g., ['UG', 'PG'] or specific levels)
        unique_levels: List of all unique levels in the column (for UG/PG matching)
        
    Returns:
        Filtered DataFrame
    """
    if not selected_levels:
        return df
    
    # Get unique levels if not provided
    if unique_levels is None:
        unique_levels = df[level_column].dropna().astype(str).str.strip().unique()
        unique_levels = [level for level in unique_levels if level]
    
    # Expand UG/PG shortcuts to actual level values
    expanded_levels = []
    for selected in selected_levels:
        selected_upper = selected.upper().strip()
        
        if selected_upper == 'UG':
            # Match UG-related levels
            ug_matches = [l for l in unique_levels if any(term in l.upper() for term in ['UG', 'UNDERGRADUATE', 'BACHELOR', 'BSC', 'BA', 'B.'])]
            expanded_levels.extend(ug_matches)
        elif selected_upper == 'PG':
            # Match PG-related levels
            pg_matches = [l for l in unique_levels if any(term in l.upper() for term in ['PG', 'POSTGRADUATE', 'MASTER', 'MSC', 'MA', 'M.', 'MS', 'MBA', 'PHD', 'DOCTORATE'])]
            expanded_levels.extend(pg_matches)
        else:
            # Use the level as-is
            expanded_levels.append(selected)
    
    # Remove duplicates while preserving order
    expanded_levels = list(dict.fromkeys(expanded_levels))
    
    # Normalize level values for comparison (case-insensitive)
    df_levels = df[level_column].astype(str).str.strip()
    expanded_levels_normalized = [level.strip() for level in expanded_levels]
    
    # Filter rows where level matches any selected level (case-insensitive)
    mask = df_levels.str.upper().isin([level.upper() for level in expanded_levels_normalized])
    filtered_df = df[mask].copy()
    
    return filtered_df


def extract_links_from_excel(df: pd.DataFrame, selected_columns: List[str]) -> pd.DataFrame:
    """
    Extract all links from selected columns in the DataFrame.
    
    Args:
        df: DataFrame containing the Excel data
        selected_columns: List of column names to extract links from
        
    Returns:
        DataFrame with columns: 'normalized_link', 'original_link', 'row_index', 'column_name'
        and all original columns from df
    """
    all_links = []
    
    for col in selected_columns:
        if col not in df.columns:
            continue
        
        # Use iterrows to get both index and row data properly
        for idx, row in df.iterrows():
            value = row[col]
            if pd.notna(value) and isinstance(value, str):
                original_link = str(value).strip()
                if original_link:  # Non-empty string
                    normalized = normalize_link(original_link)
                    row_data = row.to_dict()
                    row_data['normalized_link'] = normalized
                    row_data['original_link'] = original_link
                    row_data['row_index'] = idx
                    row_data['column_name'] = col
                    all_links.append(row_data)
    
    if all_links:
        return pd.DataFrame(all_links)
    else:
        return pd.DataFrame()


def read_txt_links(file) -> List[str]:
    """
    Read links from a .txt file (one per line).
    
    Args:
        file: Uploaded file object from Streamlit
        
    Returns:
        List of link strings (non-empty, stripped)
    """
    try:
        content = file.read().decode('utf-8')
        lines = content.split('\n')
        links = [line.strip() for line in lines if line.strip()]
        return links
    except Exception as e:
        st.error(f"Error reading TXT file: {str(e)}")
        return []


def normalize_link(url: str) -> str:
    """
    Normalize a URL for comparison:
    - Strip whitespace
    - Convert to lowercase
    - Remove trailing slashes
    
    Args:
        url: Original URL string
        
    Returns:
        Normalized URL string
    """
    if not url:
        return ""
    
    # Strip whitespace and convert to lowercase
    normalized = url.strip().lower()
    
    # Remove trailing slashes (but keep single slash for root URLs)
    normalized = normalized.rstrip('/')
    
    return normalized


def compare_links(
    txt_links: List[str], 
    excel_links_df: pd.DataFrame
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Compare TXT links with Excel links and categorize results.
    
    Args:
        txt_links: List of links from TXT file
        excel_links_df: DataFrame with Excel links (must have 'normalized_link' column)
        
    Returns:
        Tuple of (found_df, missing_df, extra_df)
        - found_df: TXT links that exist in Excel (with Excel row data)
        - missing_df: TXT links not found in Excel
        - extra_df: Excel links not in TXT file
    """
    # Normalize TXT links
    txt_normalized = [normalize_link(link) for link in txt_links]
    txt_normalized_set = set(txt_normalized)
    
    # Get unique normalized links from Excel
    if excel_links_df.empty:
        excel_normalized_set = set()
    else:
        excel_normalized_set = set(excel_links_df['normalized_link'].unique())
    
    # Find matches: TXT links that exist in Excel
    found_links_normalized = txt_normalized_set & excel_normalized_set
    missing_links_normalized = txt_normalized_set - excel_normalized_set
    extra_links_normalized = excel_normalized_set - txt_normalized_set
    
    # Build found_df: For each found TXT link, get all matching Excel rows
    found_rows = []
    txt_link_map = {normalize_link(link): link for link in txt_links}  # normalized -> original
    
    for norm_link in found_links_normalized:
        original_txt_link = txt_link_map.get(norm_link, norm_link)
        # Find all Excel rows with this normalized link
        matching_rows = excel_links_df[excel_links_df['normalized_link'] == norm_link]
        
        for _, row in matching_rows.iterrows():
            found_row = row.to_dict()
            found_row['txt_link'] = original_txt_link
            found_rows.append(found_row)
    
    found_df = pd.DataFrame(found_rows) if found_rows else pd.DataFrame()
    
    # Build missing_df: TXT links not in Excel
    missing_data = []
    for norm_link in missing_links_normalized:
        original_txt_link = txt_link_map.get(norm_link, norm_link)
        missing_data.append({'txt_link': original_txt_link, 'normalized_link': norm_link})
    
    missing_df = pd.DataFrame(missing_data) if missing_data else pd.DataFrame()
    
    # Build extra_df: Excel links not in TXT
    extra_rows = []
    for norm_link in extra_links_normalized:
        matching_rows = excel_links_df[excel_links_df['normalized_link'] == norm_link]
        for _, row in matching_rows.iterrows():
            extra_row = row.to_dict()
            extra_rows.append(extra_row)
    
    extra_df = pd.DataFrame(extra_rows) if extra_rows else pd.DataFrame()
    
    return found_df, missing_df, extra_df


def normalize_value_for_comparison(value) -> str:
    """
    Normalize a value for comparison (handle NaN, None, different types).
    
    Args:
        value: Value to normalize
        
    Returns:
        Normalized string representation
    """
    # Handle pandas NaN, None, and other null values
    if pd.isna(value) or value is None:
        return ''
    
    # Convert to string
    str_value = str(value)
    
    # Strip whitespace
    str_value = str_value.strip()
    
    # Handle empty strings and null representations
    if not str_value or str_value.lower() in ['nan', 'none', 'null', 'na', '#n/a', '#n/a error', '#ref!']:
        return ''
    
    # Convert to lowercase for case-insensitive comparison
    normalized = str_value.lower()
    
    # Remove extra whitespace
    normalized = ' '.join(normalized.split())
    
    return normalized


# ============================================================================
# STREAMLIT UI
# ============================================================================

def main():
    st.set_page_config(
        page_title="Link Checker: TXT vs Excel",
        page_icon="🔗",
        layout="wide"
    )
    
    # Title and Description
    st.title("🔗 Link Checker: TXT vs Excel")
    st.markdown("""
    **Purpose:** Check if ALL links from your .txt file are present in the Excel file.
    
    Upload an Excel file and a .txt file with links (one link per line). The app will:
    - ✅ Show which TXT links **are found** in Excel
    - ❌ Show which TXT links are **missing** in Excel (this is the main focus)
    """)
    
    st.divider()
    
    # File Upload Section
    col1, col2 = st.columns(2)
    
    with col1:
        excel_file = st.file_uploader(
            "Upload Excel file",
            type=['xlsx', 'xls'],
            help="Upload an Excel file (.xlsx or .xls)"
        )
    
    with col2:
        txt_file = st.file_uploader(
            "Upload .txt file with links (one per line)",
            type=['txt'],
            help="Upload a text file with one link per line"
        )
    
    # Check if both files are uploaded
    if not excel_file or not txt_file:
        st.warning("⚠️ Please upload both an Excel file and a .txt file to proceed.")
        return
    
    # Load Excel file
    st.subheader("📊 Excel File Processing")
    excel_sheets = load_excel(excel_file)
    
    if not excel_sheets:
        st.error("Failed to load Excel file. Please check the file format.")
        return
    
    # Sheet Selection - Check All Sheets Option
    sheet_names = list(excel_sheets.keys())
    
    check_all_sheets = st.checkbox(
        "🔍 Check ALL sheets in Excel (recommended)",
        value=True,
        help="If checked, will search for links across all sheets in the Excel file. Uncheck to search only one specific sheet."
    )
    
    if check_all_sheets:
        st.success(f"✅ Will check all {len(sheet_names)} sheet(s): {', '.join(sheet_names)}")
        
        # Show preview of first sheet
        first_sheet = sheet_names[0]
        df_preview = excel_sheets[first_sheet]
        st.markdown(f"**Preview of first sheet '{first_sheet}' (first 20 rows):**")
        st.dataframe(df_preview.head(20), use_container_width=True)
        
        # Show summary of all sheets
        with st.expander("📊 View all sheets summary"):
            sheet_summary = []
            for sheet_name in sheet_names:
                df_sheet = excel_sheets[sheet_name]
                sheet_summary.append({
                    'Sheet Name': sheet_name,
                    'Rows': len(df_sheet),
                    'Columns': len(df_sheet.columns)
                })
            summary_df = pd.DataFrame(sheet_summary)
            st.dataframe(summary_df, use_container_width=True)
        
        # Use first sheet for column selection (columns should be similar across sheets)
        df = df_preview
        selected_sheet = None  # Will check all sheets
    else:
        selected_sheet = st.selectbox(
            "Select Excel sheet to analyze",
            options=sheet_names,
            index=0,
            help="Choose which sheet from the Excel file to check"
        )
        
        df = excel_sheets[selected_sheet]
        
        # Display preview of selected sheet
        st.markdown(f"**Preview of sheet '{selected_sheet}' (first 20 rows):**")
        st.dataframe(df.head(20), use_container_width=True)
        
        st.info(f"📋 Sheet '{selected_sheet}' contains {len(df)} rows and {len(df.columns)} columns.")
    
    # Level Filter Section (only show if checking single sheet, or show for all sheets)
    st.subheader("🎓 Filter by Level (Optional)")
    
    # Detect level column from first sheet (assuming all sheets have similar structure)
    level_column = detect_level_column(df)
    selected_levels = None
    unique_levels = None
    
    if level_column:
        # Get unique levels from the column
        unique_levels = df[level_column].dropna().astype(str).str.strip().unique()
        unique_levels = sorted([level for level in unique_levels if level])
        
        if unique_levels:
            st.info(f"📊 Found 'Level' column with values: {', '.join(unique_levels)}")
            
            # Create level options with common UG/PG detection
            level_options = []
            level_labels = []
            
            # Check for UG (Undergraduate) variations
            ug_levels = [l for l in unique_levels if any(term in l.upper() for term in ['UG', 'UNDERGRADUATE', 'BACHELOR', 'BSC', 'BA', 'B.'])]
            if ug_levels:
                level_options.append('UG')
                level_labels.append(f"UG (matches: {', '.join(ug_levels[:3])}{'...' if len(ug_levels) > 3 else ''})")
            
            # Check for PG (Postgraduate) variations
            pg_levels = [l for l in unique_levels if any(term in l.upper() for term in ['PG', 'POSTGRADUATE', 'MASTER', 'MSC', 'MA', 'M.', 'MS', 'MBA', 'PHD', 'DOCTORATE'])]
            if pg_levels:
                level_options.append('PG')
                level_labels.append(f"PG (matches: {', '.join(pg_levels[:3])}{'...' if len(pg_levels) > 3 else ''})")
            
            # Add all individual levels as options
            for level in unique_levels:
                if level not in level_options:
                    level_options.append(level)
                    level_labels.append(level)
            
            # Multiselect for level filtering
            selected_levels = st.multiselect(
                "Select level(s) to filter (leave empty to include all levels)",
                options=level_options,
                default=None,
                help="Select UG, PG, or specific levels. Only rows matching selected levels will be checked."
            )
            
            # Show filter status
            if selected_levels:
                if check_all_sheets:
                    st.info(f"ℹ️ Level filter will be applied to all sheets: {', '.join(selected_levels)}")
                else:
                    df_filtered = filter_by_level(df, level_column, selected_levels, unique_levels)
                    original_count = len(df)
                    filtered_count = len(df_filtered)
                    
                    if filtered_count < original_count:
                        st.success(f"✅ Filtered to {filtered_count} row(s) matching selected level(s) (from {original_count} total rows).")
                        df = df_filtered  # Use filtered dataframe
                    else:
                        st.info(f"ℹ️ All {original_count} rows match the selected level(s).")
            else:
                st.info("ℹ️ No level filter applied - all rows will be checked.")
        else:
            st.warning(f"⚠️ 'Level' column found but contains no valid values.")
    else:
        st.info("ℹ️ No 'Level' column detected in this sheet. Skipping level filter.")
    
    # Column Selection for Links
    st.subheader("🔗 Select URL Column(s)")
    
    # Pre-select columns containing "link" or "Link" in their name
    all_columns = list(df.columns)
    pre_selected = [col for col in all_columns if 'link' in col.lower()]
    
    selected_columns = st.multiselect(
        "Select column(s) that contain links in Excel",
        options=all_columns,
        default=pre_selected if pre_selected else None,
        help="You can select one or multiple columns. All links from selected columns will be checked."
    )
    
    if not selected_columns:
        st.warning("⚠️ Please select at least one column containing links.")
        return
    
    # Read TXT Links
    st.subheader("📝 TXT File Processing")
    txt_links = read_txt_links(txt_file)
    
    if not txt_links:
        st.warning("⚠️ No valid links found in the TXT file.")
        return
    
    # Display TXT file info
    unique_txt_links = list(set(txt_links))
    st.success(f"✅ Read {len(txt_links)} link(s) from TXT file ({len(unique_txt_links)} unique).")
    
    # Show preview of TXT links
    with st.expander("Preview first 10 links from TXT file"):
        preview_df = pd.DataFrame({'Link': txt_links[:10]})
        st.dataframe(preview_df, use_container_width=True)
    
    # Extract links from Excel
    st.subheader("🔍 Comparison")
    st.markdown("**Checking all TXT links against Excel data...**")
    
    with st.spinner("Extracting links from Excel and comparing..."):
        if check_all_sheets:
            # Extract links from all sheets
            all_excel_links = []
            sheets_checked = []
            
            for sheet_name in sheet_names:
                df_sheet = excel_sheets[sheet_name]
                
                # Apply level filter if selected
                if level_column and selected_levels:
                    # Get unique levels for this sheet
                    sheet_level_column = detect_level_column(df_sheet)
                    if sheet_level_column:
                        sheet_unique_levels = df_sheet[sheet_level_column].dropna().astype(str).str.strip().unique()
                        sheet_unique_levels = sorted([level for level in sheet_unique_levels if level])
                        df_sheet = filter_by_level(df_sheet, sheet_level_column, selected_levels, sheet_unique_levels)
                
                # Extract links from this sheet
                sheet_links_df = extract_links_from_excel(df_sheet, selected_columns)
                
                if not sheet_links_df.empty:
                    # Add sheet name to each row
                    sheet_links_df['sheet_name'] = sheet_name
                    all_excel_links.append(sheet_links_df)
                    sheets_checked.append(sheet_name)
            
            if all_excel_links:
                excel_links_df = pd.concat(all_excel_links, ignore_index=True)
                st.success(f"✅ Checked {len(sheets_checked)} sheet(s): {', '.join(sheets_checked)}")
            else:
                excel_links_df = pd.DataFrame()
        else:
            # Apply level filter if selected
            if level_column and selected_levels:
                df = filter_by_level(df, level_column, selected_levels, unique_levels)
            
            # Extract links from single sheet
            excel_links_df = extract_links_from_excel(df, selected_columns)
            if not excel_links_df.empty:
                excel_links_df['sheet_name'] = selected_sheet
        
        if excel_links_df.empty:
            st.warning("⚠️ No links found in the selected Excel columns.")
            return
        
        total_excel_links = len(excel_links_df)
        unique_excel_links = excel_links_df['normalized_link'].nunique()
        st.info(f"📊 Found {total_excel_links} link(s) in Excel ({unique_excel_links} unique).")
        
        # Perform comparison
        found_df, missing_df, extra_df = compare_links(txt_links, excel_links_df)
    
    # Results Summary
    st.divider()
    st.subheader("📈 Results Summary")
    
    summary_col1, summary_col2, summary_col3, summary_col4 = st.columns(4)
    
    with summary_col1:
        st.metric("Total TXT Links", len(txt_links))
    
    with summary_col2:
        st.metric("Unique TXT Links", len(unique_txt_links))
    
    with summary_col3:
        found_count = len(found_df) if not found_df.empty else 0
        unique_found = len(set(found_df['txt_link'].unique())) if not found_df.empty else 0
        st.metric("✅ Found in Excel", f"{unique_found} / {len(unique_txt_links)}")
    
    with summary_col4:
        missing_count = len(missing_df) if not missing_df.empty else 0
        if missing_count > 0:
            st.metric("❌ Missing in Excel", missing_count, delta=f"-{missing_count}", delta_color="inverse")
        else:
            st.metric("❌ Missing in Excel", missing_count)
    
    # Display Results
    st.divider()
    
    # Found Links Section
    st.subheader("✅ Found Links (Links from TXT file that exist in Excel)")
    if not found_df.empty:
        # Prepare display columns (remove internal columns, keep important ones)
        display_cols = ['txt_link', 'original_link', 'column_name']
        
        # Add sheet_name if it exists (when checking all sheets)
        if 'sheet_name' in found_df.columns:
            display_cols.insert(2, 'sheet_name')
        
        # Add other relevant columns from original Excel (excluding internal ones)
        exclude_cols = ['normalized_link', 'row_index']
        for col in found_df.columns:
            if col not in display_cols and col not in exclude_cols:
                display_cols.append(col)
        
        # Ensure all display_cols exist in found_df
        display_cols = [col for col in display_cols if col in found_df.columns]
        
        found_display = found_df[display_cols].copy()
        st.dataframe(found_display, use_container_width=True)
        st.caption(f"Showing {len(found_df)} match(es). A single TXT link may match multiple Excel rows.")
    else:
        st.warning("⚠️ No links from TXT file were found in Excel.")
    
    # Missing Links Section - EMPHASIZED
    st.divider()
    st.subheader("❌ Missing Links (Links from TXT file NOT found in Excel)")
    
    if not missing_df.empty:
        st.error(f"⚠️ **{len(missing_df)} link(s) from your TXT file are MISSING in Excel!**")
        missing_display = missing_df[['txt_link']].copy()
        st.dataframe(missing_display, use_container_width=True, height=400)
        st.caption(f"These {len(missing_df)} link(s) need to be added to your Excel file.")
    else:
        st.success("🎉 **All TXT links were found in Excel!** No missing links.")
    
    # Extra Excel Links Section
    st.subheader("➕ Extra Links in Excel (not in TXT)")
    if not extra_df.empty:
        # Prepare display columns
        extra_display_cols = ['original_link', 'column_name']
        exclude_cols = ['normalized_link', 'row_index', 'txt_link']
        for col in extra_df.columns:
            if col not in extra_display_cols and col not in exclude_cols:
                extra_display_cols.append(col)
        
        extra_display_cols = [col for col in extra_display_cols if col in extra_df.columns]
        extra_display = extra_df[extra_display_cols].copy()
        st.dataframe(extra_display, use_container_width=True)
        st.caption(f"Showing {len(extra_df)} extra link(s) found in Excel but not in TXT file.")
    else:
        st.info("No extra links found in Excel (all Excel links are in TXT file).")
    
    # Download Section
    st.divider()
    st.subheader("💾 Download Results")
    
    download_col1, download_col2, download_col3 = st.columns(3)
    
    with download_col1:
        if not found_df.empty:
            # Prepare found data for download
            found_download = found_df[display_cols].copy() if not found_df.empty else pd.DataFrame()
            
            # Convert to Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                found_download.to_excel(writer, index=False, sheet_name='Found Links')
            output.seek(0)
            
            st.download_button(
                label="📥 Download Found Links (Excel)",
                data=output,
                file_name="found_links.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    
    with download_col2:
        if not missing_df.empty:
            # Convert missing links to Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                missing_df[['txt_link']].to_excel(writer, index=False, sheet_name='Missing Links')
            output.seek(0)
            
            st.download_button(
                label="📥 Download Missing Links (Excel)",
                data=output,
                file_name="missing_links.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    
    with download_col3:
        if not extra_df.empty:
            # Convert extra links to Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                extra_display.to_excel(writer, index=False, sheet_name='Extra Links')
            output.seek(0)
            
            st.download_button(
                label="📥 Download Extra Links (Excel)",
                data=output,
                file_name="extra_links.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    


if __name__ == "__main__":
    main()

