import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Border, Side, Alignment, Font
from datetime import date
from io import BytesIO

st.set_page_config(layout="wide", initial_sidebar_state="expanded")

# Create three columns
left_col, middle_col, right_col = st.columns([1, 3, 1])  # [1,2,1] makes middle column wider

# All content will be in the middle column
with middle_col:
    # --------- HEADER UI STYLING ---------
    st.markdown("""
    <style>
    .center { display: flex; justify-content: center; text-align: center; }
    </style>
    """, unsafe_allow_html=True)
    st.markdown("""
    <style>
    .personal-logo {
        width: 300px;
        height: 220px;
        display: block;
        margin: 0 auto;
    }
    </style>
    <svg class="personal-logo" xmlns="http://www.w3.org/2000/svg" viewBox="350 320 760 790">
        <path fill="#ffffff" d="M635 384.7c-9.6 3.3-13.8 16.6-8.1 26 2.5 4.1 8.3 6.6 15.6 6.8 6.6.1 9.9 1.4 11.6 4.6 1.7 3.3 1.6 127.2-.1 132.5-3.8 11.5-11.9 21-21.5 25.3s-37.7 20.3-45.5 25.9c-15.7 11.3-17.2 12.6-30.9 26.2-18 17.7-22.2 22.8-33.5 39.8-8.8 13.3-22.3 39.8-27.4 53.7-5.5 15-11.8 41.3-14 58-2.1 15.6-2.2 48-.3 63 3 23.6 5.2 33.9 11.6 53 5.5 16.5 6 17.7 15.7 37 21.9 43.4 57.8 81.2 100.3 105.3 27.2 15.4 41.7 21 70 27.3 23.2 5.1 48.7 6.9 72.2 5 15.7-1.2 42.6-7.2 60-13.2 14-4.9 41-18.7 54.3-27.8 5.2-3.6 11.4-7.8 13.7-9.3 2.3-1.6 11-9.2 19.3-16.9 18.7-17.4 35.5-38 46.8-57.4 9.4-16.1 23.9-51.3 27.3-66.4 5.3-23.8 7.1-37 7.6-58.7.5-19.3.3-24.2-1.6-38-3.9-28.6-6.7-39.9-16.1-65-4.9-13.2-13.7-32.1-16.4-35.4-.7-.8-2.7-4.2-4.6-7.5-1.8-3.3-7.1-11.1-11.8-17.4-23.4-31.5-62.6-63.6-93.6-76.8-13.6-5.7-22.7-13.6-27.8-24l-3.3-6.8-.5-60.5c-.3-33.3-.2-62.8.2-65.5 1-6.9 3.6-9 12.3-9.9 7.6-.8 10.8-2.1 14.8-6.3 7.2-7.7 5.1-19.9-4.5-25.3l-4.3-2.5h-92c-69.2 0-92.8.3-95.5 1.2m130.5 199.7c18.6 2.6 44.8 11 65.9 21.1 15.4 7.4 17.2 8.5 33.1 19.9 18.9 13.6 42.3 37.2 53.8 54.4 2.1 3.1 4.5 6.4 5.2 7.2s3 4.6 5.1 8.5c15.6 28.6 23.7 51.9 29.1 83 2.6 14.8 2.8 18 2.8 43 0 18.1-.4 28.3-1.2 31-.7 2.2-2 8.3-2.9 13.5-1.8 10.3-5 23.3-6.4 26.5-.6 1.1-2.4 6-4.1 10.9-3.7 10.7-14.5 32.9-21.7 44.7-12.8 20.8-30.9 41.3-50 56.6-13.4 10.7-41.4 29-47.3 30.8-1.3.4-5.5 2.2-9.4 4-24.5 11.2-67.8 20-89.2 18.1-12.1-1.1-24.3-3.3-30.3-5.4-6.1-2.2-21.7-10.5-28.9-15.4-7-4.8-21.8-20.3-26.9-28.2-7-10.9-13.8-26.3-15.6-35.2-4.4-21.8-4.1-36.5 1.1-56.4 4.5-17.3 11.1-30.5 21.7-42.9 9.2-10.8 17.5-17.8 28.2-23.9 17.4-10 26.5-12.7 50.9-14.7 32.8-2.8 53.3-10.1 73.4-26.2 14.2-11.3 24.9-25.3 33-43 4.6-9.9 6.2-15.6 10.1-34.6 3.3-16.2-1.5-47.2-10.2-66.7-7.5-16.6-22.7-35.6-34.9-43.5-3.7-2.4-7-4.8-7.4-5.4-1.1-1.8-17.4-9.6-25-12-3.8-1.2-8.5-2.7-10.4-3.3s-9.5-1.6-16.9-2.2c-12.2-1.1-13.7-1.4-15.4-3.6-2.9-3.6-2.1-8.9 1.7-11.5 2.8-1.8 4.1-1.9 15-1.4 6.6.3 17.4 1.4 24 2.3m-57.7 2.6c-2.3 8.9 2.2 18.9 10.3 23.1q4.2 2.1 13.8 3c19.7 1.8 30.3 4.5 42.6 10.6 20.8 10.4 39.5 31 48.7 53.5 5.4 13.4 8.6 35.4 6.9 48.2-4.3 32-16.6 54.9-39.4 73.1-16.8 13.4-33.8 19.3-61.9 21.5-23.9 1.8-34.6 4.4-51.2 12.5-23.9 11.6-42.7 30.4-55.7 55.7-6.5 12.8-8.3 18.2-11.5 34.7-2.4 12.1-2.6 15.1-2.1 28.1.8 21.1 4.6 36.1 13.6 53.5 5.8 11.2 15.1 24.3 22.4 31.5 3.1 3 5.4 5.6 5.3 5.8-.7.6-21.7-8.8-29.9-13.4-42.6-24.2-74.1-57.5-96.7-102.4-5.5-11-14.2-34.4-16.8-45.5-10.6-44.2-10.8-79.6-.6-120.9 7.3-29.4 15.2-47.7 31.2-72.5 27.1-42.2 66.7-73.5 116.9-92.6 12.6-4.8 51.6-13.3 54.4-11.8.4.1.2 2.1-.3 4.3Z"/>
        <path fill="#ffffff" d="m683.7 905.7-4.7 4.8 17.5 17.5 17.5 17.5-17.6 17.9-17.5 17.9 5 5.1 5.1 5.1 22.5-22.5c12.4-12.4 22.5-22.9 22.5-23.4 0-1.2-43.2-44.6-44.5-44.6-.5 0-3.2 2.1-5.8 4.7m51.5 78 .3 6.8h60l.3-6.8.3-6.7h-61.2zm29.1-331.8c-11.6 2.5-21.5 4.9-21.9 5.4-.4.4 1.9 3.4 5.1 6.7l6 6-15.5 15.5-15.5 15.5-12-12c-6.6-6.6-12.5-12-13-12-1.3 0-52.5 51.2-52.5 52.5 0 1.6 8.4 9.5 10 9.5.8 0 10.7-9.2 22-20.5l20.5-20.5 12 12c6.6 6.6 12.5 12 13 12 .6 0 10.3-9.2 21.4-20.5l20.3-20.5 6.5 5.8c3.5 3.1 6.7 5.7 7.1 5.7.6 0 9.1-39.8 9.2-43.3 0-1.2-.3-2.1-.7-2.1-.5.1-10.3 2.2-22 4.8Z"/>
        <path fill="#ffffff" d="M753 745v40h16v-80h-16zm-63 8.5v31.6l7.5-.3 7.6-.3.1-31 .2-31-7.7-.3-7.7-.3zm31.4-17.2c-.2.7-.3 11.8-.2 24.7l.3 23.5 7.8.3 7.7.3V735h-7.5c-5.2 0-7.7.4-8.1 1.3m-60.1 14.4-3.3.4V785h16l-.2-17.3-.3-17.2-4.5-.1c-2.5-.1-6 .1-7.7.3Z"/>
    </svg>
    """, unsafe_allow_html=True)
    st.markdown("""
    <style>
    .center {
        display: block;
        text-align: center;
        line-height: 1.3;
    }
    </style>
    """, unsafe_allow_html=True)

    st.markdown(
        "<h2 class='center' style='color:rgb(70, 130, 255);'>"
        "An <span style='color:#ffffff; white-space:nowrap;'>EsteStyle</span> Streamlit Page<br>"
        "Where Python Wiz Meets Data Biz!"
        "</h2>",
        unsafe_allow_html=True,
    )
    st.markdown("<h3 class='center' style='color: rgb(135, 206, 250);'>🏨 Originally created for Best Western at Firestone 🛎️</h3>", unsafe_allow_html=True)
    st.markdown("<h3 class='center' style='color: rgb(135, 206, 250);'>🤖 By Esteban C Loetz 📟</h3>", unsafe_allow_html=True)
    st.markdown("---")
    st.markdown("<h3 class='center' style='color: rgb(112, 128, 140);'>📄 In-House Guest List Transcriber 🖋️</h3>", unsafe_allow_html=True)
    st.write("")
    st.markdown("""
    ### 📋 Steps to Export Guest List:
1. Open the '**Front Office**' user tab
2. Select '**Reports**' from the top navigation bar
3. Click '**Front Office**' tab that appears
4. Hover over '**Reports**' (Bar Graph Icon) at right of screen
5. Select '**In House Guest**' from dropdown menu
6. Click '**Refresh**' button
7. Click '**Export**' button
8. Select '**Excel**'
    
    #### 📁 An '**In_House_Guests**' file will be created in your Downloads folder.
    #### 🔄 Use this file as input for the transcription automation below.
    """)
    st.markdown("---")

def apply_excel_formatting(ws, guest_data_dict):
    """Formats the new workbook and populates data."""
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    vertical_only_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style=None), bottom=Side(style=None)
    )
    center_aligned_text = Alignment(horizontal='center', vertical='center')

    # Set column widths
    col_widths = {
        'A': 7, 'B': 31, 'C': 10, 'D': 5, 'E': 5, 'F': 3,
        'G': 7, 'H': 31, 'I': 10, 'J': 5, 'K': 5
    }
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    # Set a consistent height for data rows (Rows 2 to 32)
    for row_num in range(2, 34):
        ws.row_dimensions[row_num].height = 14.5

    # Loop through the cells once to apply border and alignment
    # Skip row 2 (the empty row) when applying borders
    for row in range(3, 34):  # Start from row 3 to skip the empty row
        for col in range(1, 12):
            cell = ws.cell(row=row, column=col)
            # Apply special border for column 6 (the empty separator column)
            if col == 6:
                cell.border = vertical_only_border
            else:
                cell.border = thin_border
            cell.alignment = center_aligned_text

    # Add Date and Headers
    bold_font = Font(bold=True)
    
    # Apply date with bold formatting
    ws['B1'] = 'GUEST LIST DATE:'
    ws['B1'].alignment = Alignment(horizontal='right')
    
    ws['C1'] = date.today().strftime('%Y-%m-%d')
    ws['C1'].font = bold_font

    ws['D1'] = date.today().strftime('%A').upper()
    ws['D1'].font = bold_font
    
    headers = ['ROOM', 'GUEST NAME', 'RATE', 'PET', 'INIT', '',
               'ROOM', 'GUEST NAME', 'RATE', 'PET', 'INIT']
    start_col, start_row = 1, 3  # Changed from 2 to 3 to add empty line
    for i, header in enumerate(headers):
        cell = ws.cell(row=start_row, column=start_col + i, value=header)
        cell.font = bold_font

    # Room numbers for column A (Left side)
    room_numbers_col_1 = [105, 106, 107, 108, 109, 110, 111, 112, 114, 115,
                          201, 202, 203, 204, 205, 206, 207, 208, 209, 210,
                          211, 212, 214, 215, 216, 217, 218, 219, 220, 221]
    # Room numbers for column G (Right side)
    room_numbers_col_8 = [222, 223, 224, 225, 226,
                          301, 302, 303, 304, 305, 306, 307, 308, 309, 310,
                          311, 312, 314, 315, 316, 317, 318, 319, 320,
                          321, 322, 323, 324, 325, 326]

    start_row_rooms = 4

    # Populate room numbers for both columns
    for i, room_number in enumerate(room_numbers_col_1):
        cell = ws.cell(row=start_row_rooms + i, column=1, value=room_number)
        cell.font = bold_font
    for i, room_number in enumerate(room_numbers_col_8):
        cell = ws.cell(row=start_row_rooms + i, column=7, value=room_number)
        cell.font = bold_font

    # Populate guest data (Part 4)
    for row_idx in range(3, 34):
        # Column A (Room numbers, starting in row 3)
        room_to_match_col_1 = ws.cell(row=row_idx, column=1).value
        if room_to_match_col_1 in guest_data_dict:
            guest_info = guest_data_dict[room_to_match_col_1]
            ws.cell(row=row_idx, column=2, value=guest_info['Guest_Name'])  # Col B (Name)
            ws.cell(row=row_idx, column=3, value=guest_info['Rate'])        # Col C (Rate)

        # Column G (Room numbers, starting in row 3)
        room_to_match_col_7 = ws.cell(row=row_idx, column=7).value
        if room_to_match_col_7 in guest_data_dict:
            guest_info = guest_data_dict[room_to_match_col_7]
            ws.cell(row=row_idx, column=8, value=guest_info['Guest_Name'])  # Col H (Name)
            ws.cell(row=row_idx, column=9, value=guest_info['Rate'])        # Col I (Rate)

    return ws

# --- MAIN APP LOGIC ---
with middle_col:
    st.subheader("📥 Download file for transcription:")
    st.write('')
    st.markdown("Upload your **'In_House_Guests.xls'** file to generate the final, formatted guest list as a new `.xlsx` file.")
    st.markdown("This eliminates the need for manual pen & paper transcription!")
    
    # Part 1: STREAMLIT FILE UPLOAD
    uploaded_file = st.file_uploader("", type=['xls', 'xlsx'])
    
    # ==========================================
    # BLOCK A: THE RAW DEBUG DUMP (Admin Only)
    # ==========================================
    if "debug" in st.query_params and st.query_params["debug"] == "true":
        if uploaded_file is not None:
            try:
                # Read absolutely EVERYTHING with zero assumptions
                raw_df = pd.read_excel(uploaded_file, sheet_name='Sheet1', header=None, dtype=str)
                
                st.warning("🚨 RAW EXCEL DUMP START 🚨")
                st.write(f"Total Rows found: {raw_df.shape[0]} | Total Columns found: {raw_df.shape[1]}")
                st.dataframe(raw_df)
                st.warning("🚨 RAW EXCEL DUMP END 🚨")
            except Exception as e:
                st.error(f"Error reading raw file: {e}")
                
    # ==========================================
    # BLOCK B: MAIN PROCESSING LOGIC (For Everyone!)
    # ==========================================
    if uploaded_file is not None:
        try:
            # 1. Read everything as strings to prevent Pandas from making assumptions
            raw_df = pd.read_excel(uploaded_file, sheet_name='Sheet1', header=None, dtype=str)
            st.success(f"Successfully read data from **{uploaded_file.name}**.")
    
            header_row_idx = None
            room_col_idx = None
            guest_col_idx = None
            rate_col_idx = None
    
            # 2. DYNAMICALLY LOCATE THE EXACT HEADERS
            for idx, row in raw_df.head(30).iterrows():
                row_values = [str(val).strip() for val in row.values]
                
                if 'Room' in row_values and 'Guest Name' in row_values and 'Rate' in row_values:
                    header_row_idx = idx
                    room_col_idx = row_values.index('Room')
                    guest_col_idx = row_values.index('Guest Name')
                    rate_col_idx = row_values.index('Rate')
                    break
    
            # Safety Check
            if header_row_idx is None:
                st.error("❌ Structure mismatch: Could not find a row containing the exact headers: 'Room', 'Guest Name', and 'Rate'.")
                st.stop()
    
            # 3. SLICE THE DATAFRAME
            df = raw_df.iloc[header_row_idx + 1:].reset_index(drop=True)
            df = df.iloc[:, [room_col_idx, guest_col_idx, rate_col_idx]].copy()
            df.columns = ['Room_Raw', 'Guest_Name', 'Rate_Raw']
    
            # 4. Filter out everything after 'Total Rooms'
            stop_row_index = df[df.iloc[:, 0].astype(str).str.contains('Total Rooms', na=False)].index
            if not stop_row_index.empty:
                df = df.iloc[:stop_row_index[0]]
                
            # Hiding the secondary sliced dataframe check behind the debug URL parameter too!
            if "debug" in st.query_params and st.query_params["debug"] == "true":
                st.write(f"🎯 Found headers on row {header_row_idx + 1}! Mapping -> Room: Col {room_col_idx}, Guest: Col {guest_col_idx}, Rate: Col {rate_col_idx}")
                st.dataframe(df)
                
            # === DATA CLEANING AND PROCESSING (Now safely inside the try block!) ===

            # Fill any NaN/blank values in 'Room_Raw' with a placeholder string ('0-')
            df['Room_Raw'] = df['Room_Raw'].fillna('0-').astype(str)

            # Extract the room number (before the dash, e.g., '107-A' -> '107')
            df['Room_Number'] = df['Room_Raw'].str.split('-').str[0]

            # Convert extracted room numbers to integers for matching against worksheet rows
            df['Room_Number'] = df['Room_Number'].astype(int)

            # Remove placeholder rows created from blank/NaN room entries
            df.drop(df[df['Room_Number'] == 0].index, inplace=True)

            # Clean the Rate column: strip '$', normalize empty strings, and cast to float
            df['Rate'] = df['Rate_Raw'].astype(str).str.strip('$').replace('', '0.0').astype(float)

            # Drop any rows where Room_Number ended up missing after parsing
            df.dropna(subset=['Room_Number'], inplace=True)

            # Normalize Guest_Name to stripped strings so joining duplicates won't choke on NaN
            df['Guest_Name'] = df['Guest_Name'].fillna('').astype(str).str.strip()

            # Normalize raw room labels once for suffix checking
            room_raw = df['Room_Raw'].str.strip().str.upper()

            # Rank '-A' and unsuffixed rooms (0) ahead of '-B'/'-C' folios (1) so primary rates win
            df['_rank'] = room_raw.apply(lambda r: 0 if r.endswith('-A') or '-' not in r else 1)

            # Sort deterministically by room and folio rank, then collapse duplicate rooms into one row
            grouped_df = (
                df.sort_values(['Room_Number', '_rank'])
                .groupby('Room_Number', as_index=True)
                .agg({
                    # Deduplicate while preserving order so identical names aren't repeated
                    'Guest_Name': lambda names: ' / '.join(dict.fromkeys(n for n in names if n)),
                    # Pull the folio rate from the highest-priority row ('-A' or plain room)
                    'Rate': 'first',
                })
            )

            # Build the lookup dict explicitly so duplicate-index quirks can't sneak past
            guest_data_dict = {}
            for room_num, row in grouped_df.iterrows():
                guest_data_dict[int(room_num)] = {
                    'Guest_Name': row['Guest_Name'],
                    'Rate': row['Rate'],
                }

            # Report both unique rooms matched and total guest/folio rows parsed
            st.info(f"Loaded **{len(guest_data_dict)}** unique rooms (**{len(df)}** total guest rows).")
    
            # CREATE AND POPULATE NEW WORKBOOK
            new_wb = Workbook()
            new_ws = new_wb.active
            new_ws.page_setup.orientation = new_ws.ORIENTATION_LANDSCAPE
            new_ws = apply_excel_formatting(new_ws, guest_data_dict)
    
            # PREPARE AND SAVE THE FINAL WORKBOOK (for download)
            output = BytesIO()
            new_wb.save(output)
            processed_data = output.getvalue()
            final_file_name = f"In House Guest List {date.today().strftime('%Y%m%d')}.xlsx"
    
            if st.download_button(
                label="Download Final Guest List (.xlsx)",
                data=processed_data,
                file_name=final_file_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                help="Click to download the newly created and formatted guest list file."
            ):
                st.snow()  # Let it snow!
                st.write("<span style='color: rgb(0, 191, 255);'>That's 🥶 COOL baby 🍼! </span>", unsafe_allow_html=True)
            else:
                st.balloons()  # Show balloons when the file is first loaded

        except KeyError as e:
            st.error(f"Error: Could not find the expected data. Please check 'Sheet1' structure: {e}")
        except ValueError as e:
            st.error(f"Error: Data conversion failed. Check if Room Numbers or Rates are valid. Details: {e}")
        except Exception as e:
            st.error(f"An unexpected error occurred during processing: {e}")

    else:
        st.info("Awaiting file upload... Once uploaded, your new file will be ready for download below.")
