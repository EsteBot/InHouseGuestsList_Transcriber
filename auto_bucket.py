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

    st.markdown("<h2 class='center' style='color:rgb(70, 130, 255);'>An EsteStyle Streamlit Page<br>Where Python Wiz Meets Data Biz!</h2>", unsafe_allow_html=True)
    st.markdown("<img src='https://1drv.ms/i/s!ArWyPNkF5S-foZspwsary83MhqEWiA?embed=1&width=307&height=307' width='300' style='display: block; margin: 0 auto;'>", unsafe_allow_html=True)
    st.markdown("<h3 class='center' style='color: rgb(135, 206, 250);'>🏨 Originally created for Best Western at Firestone 🛎️</h3>", unsafe_allow_html=True)
    st.markdown("<h3 class='center' style='color: rgb(135, 206, 250);'>🤖 By Esteban C Loetz 📟</h3>", unsafe_allow_html=True)
    st.markdown("##")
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
        'A': 7, 'B': 31, 'C': 10, 'D': 5, 'E': 5,'F': 3, 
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
    # Room numbers for column H (Right side)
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
            ws.cell(row=row_idx, column=2, value=guest_info['Guest_Name']) # Col B (Name)
            ws.cell(row=row_idx, column=3, value=guest_info['Rate'])       # Col C (Rate)

        # Column H (Room numbers, starting in row 3)
        room_to_match_col_7 = ws.cell(row=row_idx, column=7).value
        if room_to_match_col_7 in guest_data_dict:
            guest_info = guest_data_dict[room_to_match_col_7]
            ws.cell(row=row_idx, column=8, value=guest_info['Guest_Name']) # Col H (Name)
            ws.cell(row=row_idx, column=9, value=guest_info['Rate'])      # Col I (Rate)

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
    # Shifted left so it runs INDEPENDENTLY of the debug URL parameter check!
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

            # Convert to the final {room_int: {'Guest_Name': ..., 'Rate': ...}} lookup dict
            guest_data_dict = grouped_df.to_dict('index')

            # Report both unique rooms matched and total guest/folio rows parsed
            st.info(f"Loaded **{len(guest_data_dict)}** unique rooms (**{len(df)}** total guest rows).")

            # Build the dictionary (guaranteed unique index now!)
            guest_data_dict = grouped_df.to_dict('index')
            st.info(f"Loaded **{len(guest_data_dict)}** unique rooms (**{len(df)}** total guest rows).")
    
            # Build the dictionary
            guest_data_dict = df.set_index('Room_Number')[['Guest_Name', 'Rate']].to_dict('index')
            st.info(f"Loaded **{len(guest_data_dict)}** guest records.")
    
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

