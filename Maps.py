import streamlit as st
from io import BytesIO
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from typing import Union, IO
# from utils.auth import check_login

# check_login()


st.set_page_config(layout="wide",page_title="Map")
st.write("this is a protected page.")
def color_seats_in_map(map_excel, seats_excel, color, col_name_input, separator_input):
    if len(col_name_input) == 0: col_name_input = 'Seat_Info'
    if len(separator_input) == 0: separator_input = ':'
    color_map = {
        "red": "FF5733",
        "green": "28A745",
        "blue": "007BFF"
    }
    if color not in color_map:
        raise ValueError("Color must be one of 'red', 'green', or 'blue'.")
    color_code = color_map[color]
    fill = PatternFill(start_color=color_code, end_color=color_code, fill_type="solid")

    seats_df = pd.read_excel(seats_excel)
    if col_name_input not in seats_df.columns:
        raise ValueError(f"The seats Excel file must contain a '{col_name_input}' column.")

    seat_ids = set(seats_df[col_name_input].astype(str).tolist())
    seat_ids_combined = []
    for seat_id in seat_ids:
        seat_id_parts = seat_id.strip().split(separator_input)
        seat_id_parts = [s for s in seat_id_parts if s.strip()]
        if seat_id_parts:
            seat_ids_combined.append(seat_id_parts[-1].strip())

    seat_ids = []
    for seat_id in seat_ids_combined:
        seats = seat_id.split(',')
        seats = [s.strip() for s in seats if s.strip()]
        seat_ids.extend(seats)
    seat_ids = set(seat_ids)

    wb = load_workbook(map_excel)
    ws = wb.active  # Use the first sheet

    for row in ws.iter_rows():
        for cell in row:
            if cell.value and str(cell.value).strip() in seat_ids:  # Ensure cell.value is not None
                cell.fill = fill# Apply color
                cell.value = f"{cell.value}'"  # Append single quote

    output = BytesIO()
    wb.save(output)
    output.seek(0)  # Reset pointer to the beginning of the stream
    return output

def real_input(st_obj, content):
    st_obj.markdown(f'<h4>{content}</h4>', unsafe_allow_html=True)
    text_input = st_obj.text_input(" ", key=f"{content}")
    st_obj.markdown(f"**{content}:** <code>{text_input if len(text_input) > 0 else 'None'}</code>", unsafe_allow_html=True)
    st_obj.divider()
    return text_input.strip()

# Streamlit app code
st.title("Seat Map Colorizer")

col1, col2 = st.columns(2)
with col1:
    separator = real_input(st, "Separator")
    st.markdown('<h4>Upload Map Excel File</h4>', unsafe_allow_html=True)
    map_file = st.file_uploader("Upload Map Excel File", type=["xlsx"],label_visibility="hidden")
with col2:
    col_name = real_input(st, "Column Name")
    st.markdown('<h4>Upload Seats Excel File</h4>', unsafe_allow_html=True)
    seats_file = st.file_uploader("Upload Seats Excel File", type=["xlsx"],label_visibility="hidden")

st.divider()

color = st.selectbox("Select a Color", options=["red", "green", "blue"])

if map_file is not None and seats_file is not None:
    st.divider()  # Separate the button from previous inputs
    if st.button("Color Seats",use_container_width=True):
        try:
            result_excel = color_seats_in_map(
                map_file, seats_file, color, 
                col_name_input=col_name,
                separator_input=separator
            )
            st.success("Seats have been colored successfully!")
            st.download_button(
                label="Download Colored Map",
                data=result_excel,
                file_name="colored_map.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"An error occurred: {e}")
else:
    st.info("Please upload both the map and seats Excel files to proceed.")
