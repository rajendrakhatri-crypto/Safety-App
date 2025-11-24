import streamlit as st
import pandas as pd
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
import os

# ================= SETTINGS =================
SAVE_FOLDER = r"C:\Users\singhra\Desktop\Safety_App_Data"
EXCEL_FILE = os.path.join(SAVE_FOLDER, "safety_records.xlsx")
PHOTO_FOLDER = os.path.join(SAVE_FOLDER, "photos")

os.makedirs(SAVE_FOLDER, exist_ok=True)
os.makedirs(PHOTO_FOLDER, exist_ok=True)

st.set_page_config(page_title="Safety Observation Checklist", layout="wide")
st.title("📋 Safety Observation Checklist (Excel Style)")

# ================= SINGLE-ROW HEADERS =================
header_cols = st.columns([2,2,2,2,2,2,3,3,2,2,3])  # Adjust widths
headers = [
    "Timestamp","Name","Designation","Location","Category","Responsibility",
    "Description","Correction","Photo Name","Target Date","Embedded Photo"
]
for col, header in zip(header_cols, headers):
    col.markdown(f"**{header}**")

# ================= FORM INPUT ROW =================
with st.form("excel_row_form"):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    col1, col2, col3, col4, col5, col6, col7, col8, col9, col10, col11 = st.columns([2,2,2,2,2,2,3,3,2,2,3])

    with col1:
        st.text_input("Timestamp", value=timestamp, disabled=True, key="ts")
    with col2:
        name = st.text_input("Name", key="name")
    with col3:
        designation = st.text_input("Designation", key="desig")
    with col4:
        location = st.text_input("Location", key="loc")
    with col5:
        category = st.selectbox("Category", ["Unsafe Act","Unsafe Condition","Near Miss","Positive Observation"], key="cat")
    with col6:
        responsibility = st.text_input("Responsibility", key="resp")
    with col7:
        description = st.text_area("Description", height=80, key="desc")
    with col8:
        correction = st.text_area("Correction", height=80, key="correction")
    with col9:
        photo_name_input = st.text_input("Photo Name", key="pname")
    with col10:
        target_date = st.date_input("Target Date", key="tdate")
    with col11:
        photo = st.file_uploader("Embedded Photo", type=["jpg","jpeg","png"], key="photo")

    submitted = st.form_submit_button("✔ Submit Row")

# ================= SAVE TO EXCEL =================
if submitted:
    timestamp_safe = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

    # Save photo
    photo_name = "No Photo"
    photo_path = None
    if photo:
        safe_name = photo.name.replace(" ", "_")
        photo_name = f"{timestamp_safe}_{safe_name}"
        photo_path = os.path.join(PHOTO_FOLDER, photo_name)
        with open(photo_path, "wb") as f:
            f.write(photo.getbuffer())

    # Create Excel if not exists
    if not os.path.exists(EXCEL_FILE):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(headers)  # Header row
        workbook.save(EXCEL_FILE)

    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook.active
    row = sheet.max_row + 1

    # Fill row data
    sheet.cell(row, 1).value = timestamp
    sheet.cell(row, 2).value = name
    sheet.cell(row, 3).value = designation
    sheet.cell(row, 4).value = location
    sheet.cell(row, 5).value = category
    sheet.cell(row, 6).value = responsibility
    sheet.cell(row, 7).value = description
    sheet.cell(row, 8).value = correction
    sheet.cell(row, 9).value = photo_name_input if photo_name_input else photo_name
    sheet.cell(row,10).value = str(target_date)
    sheet.cell(row,11).value = photo_name

    # Insert photo
    if photo_path:
        img = XLImage(photo_path)
        max_size = 120
        ratio = min(max_size / img.width, max_size / img.height)
        img.width = int(img.width * ratio)
        img.height = int(img.height * ratio)
        sheet.add_image(img, f"K{row}")

    workbook.save(EXCEL_FILE)
    st.success("✔ Record Saved Successfully!")

# ================= SHOW TABLE =================
st.subheader("📊 Records Table")
if os.path.exists(EXCEL_FILE):
    df = pd.read_excel(EXCEL_FILE)
    st.dataframe(df, width=1200, height=400)
else:
    st.info("No records found yet.")

# ================= DOWNLOAD BUTTON =================
if os.path.exists(EXCEL_FILE):
    with open(EXCEL_FILE, "rb") as f:
        st.download_button(
            label="⬇ Download Excel File",
            data=f,
            file_name="safety_records.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
