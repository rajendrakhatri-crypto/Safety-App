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

# Create required folders if missing
os.makedirs(SAVE_FOLDER, exist_ok=True)
os.makedirs(PHOTO_FOLDER, exist_ok=True)

# ================= UI =================
st.set_page_config(page_title="Safety Observation Checklist", layout="centered")
st.title("📋 Safety Observation Checklist")
st.write("Please fill the details below.")

# ================= FORM =================
with st.form("obs_form"):
    name = st.text_input("👤 Observer Name")
    designation = st.text_input("🏷 Designation")
    location = st.text_input("📍 Location")

    category = st.selectbox("⚠️ Observation Type", [
        "Unsafe Act", "Unsafe Condition", "Near Miss", "Positive Observation"
    ])

    description = st.text_area("📝 Describe the observation")
    photo = st.file_uploader("📷 Upload Photo (optional)", type=["jpg", "jpeg", "png"])

    corrective_action = st.text_area("🛠 Proposed Corrective Action")
    target_date = st.date_input("📅 Possible Target Date")
    responsibility = st.text_input("🧑‍💼 Responsible Person/Department")

    submitted = st.form_submit_button("Submit Record")

# ================= SAVE DATA =================
if submitted:
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

    # ---- Save Photo ----
    photo_name = "No Photo"
    photo_path = None

    if photo:
        photo_name = f"{timestamp}_{photo.name}"
        photo_path = os.path.join(PHOTO_FOLDER, photo_name)
        with open(photo_path, "wb") as f:
            f.write(photo.getbuffer())

    # ---- Create Excel if missing ----
    if not os.path.exists(EXCEL_FILE):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append([
            "Timestamp", "Name", "Designation", "Location", "Category",
            "Description", "Photo Name", "Proposed Corrective Action",
            "Possible Target Date", "Responsibility", "Embedded Photo"
        ])
        workbook.save(EXCEL_FILE)

    # ---- Load Excel ----
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook.active
    row = sheet.max_row + 1

    # ---- Store text data ----
    sheet.cell(row, 1).value = timestamp
    sheet.cell(row, 2).value = name
    sheet.cell(row, 3).value = designation
    sheet.cell(row, 4).value = location
    sheet.cell(row, 5).value = category
    sheet.cell(row, 6).value = description
    sheet.cell(row, 7).value = photo_name
    sheet.cell(row, 8).value = corrective_action
    sheet.cell(row, 9).value = str(target_date)
    sheet.cell(row,10).value = responsibility

    # ---- Insert image in Excel ----
    if photo_path:
        img = XLImage(photo_path)
        img.width, img.height = 120, 120
        sheet.add_image(img, f"K{row}")

    workbook.save(EXCEL_FILE)

    st.success("✔ Record submitted successfully!")
    st.info(f"📁 Saved at: {EXCEL_FILE}")

    if photo:
        st.image(photo, caption="📷 Uploaded Photo Preview", use_container_width=True)
