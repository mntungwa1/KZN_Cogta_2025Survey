import streamlit as st
st.set_page_config(page_title="KZN Hazard Risk Assessment", layout="wide")
st.markdown("<style>div.block-container{padding-top: 1rem;}</style>", unsafe_allow_html=True)

import pandas as pd
import geopandas as gpd
import folium
from streamlit_folium import st_folium
from shapely.geometry import Point
from pathlib import Path
from datetime import datetime, date
import os, smtplib, re, zipfile
from email.message import EmailMessage
from docx import Document
from fpdf import FPDF

# ----------------- CONFIG -----------------
BASE_DIR = Path(r"C:\Temp\kzn")
SAVE_DIR = BASE_DIR / "Responses"
MASTER_CSV = BASE_DIR / "all_submissions.csv"
EXCEL_PATH = Path("RiskAssessmentTool.xlsm")    # Keep next to the app or adjust
GEOJSON_PATH = Path("KZN_wards.geojson")        # Keep next to the app or adjust
LOGO_PATH = "Logo.png"
SRK_LOGO_PATH = "SRK_Logo.png"

# Ensure base dirs exist early
for p in [BASE_DIR, SAVE_DIR, MASTER_CSV.parent]:
    try:
        p.mkdir(parents=True, exist_ok=True)
    except Exception:
        pass

# ----------------- SECRETS -----------------
EMAIL_ADDRESS = st.secrets.get("EMAIL_ADDRESS", "").strip()
EMAIL_PASSWORD = st.secrets.get("EMAIL_PASSWORD", "").strip()
APP_PASSWORD = st.secrets.get("APP_PASSWORD", "kzn!23@")
ADMIN_PASSWORD = st.secrets.get("ADMIN_PASSWORD", "kzn!23&")
_admin_email = st.secrets.get("ADMIN_EMAIL", "").strip()
ADMIN_EMAILS = [e for e in {_admin_email, EMAIL_ADDRESS, "dingaanm@gmail.com"} if e]

# ----------------- UTILS -----------------
def ensure_save_dir():
    for p in [BASE_DIR, SAVE_DIR, MASTER_CSV.parent]:
        p.mkdir(parents=True, exist_ok=True)

def safe_filename(name):
    return re.sub(r'[^A-Za-z0-9_-]', '_', str(name or ""))

ensure_save_dir()

# ----------------- AUTH -----------------
def password_protection():
    if "authenticated" not in st.session_state:
        st.session_state["authenticated"] = False
    password = st.text_input("Enter password to access the app:", type="password")
    if st.button("Login"):
        if password == APP_PASSWORD:
            st.session_state["authenticated"] = True
            st.success("Access granted. Please continue.")
            st.rerun()
        else:
            st.error("Incorrect password.")

# ----------------- DATA LOAD -----------------
@st.cache_data(show_spinner=False, ttl=3600)
def load_hazards_from_excel(path):
    df = pd.read_excel(path, sheet_name="Hazard information", skiprows=1)
    return df.iloc[:, 0].dropna().astype(str).tolist()

@st.cache_data(show_spinner=False, ttl=3600)
def load_ward_gdf(path):
    gdf = gpd.read_file(path)
    if gdf.crs is None:
        gdf.set_crs(epsg=4326, inplace=True)
    else:
        gdf = gdf.to_crs(epsg=4326)
    _ = gdf.sindex
    return gdf

def hazards_source_ui():
    if EXCEL_PATH.exists():
        try:
            return load_hazards_from_excel(EXCEL_PATH)
        except Exception as e:
            st.error("Failed to read hazards from '{}': {}".format(EXCEL_PATH, e))
    st.warning("RiskAssessmentTool.xlsm not found or unreadable. Upload an Excel file with a 'Hazard information' sheet.")
    up = st.file_uploader("Upload hazards Excel", type=["xls", "xlsx", "xlsm"])
    if up:
        try:
            df = pd.read_excel(up, sheet_name="Hazard information", skiprows=1)
            return df.iloc[:, 0].dropna().astype(str).tolist()
        except Exception as e:
            st.error("Could not parse uploaded file: {}".format(e))
    return []

def wards_source_ui():
    if GEOJSON_PATH.exists():
        try:
            return load_ward_gdf(GEOJSON_PATH)
        except Exception as e:
            st.error("Failed to load wards from '{}': {}".format(GEOJSON_PATH, e))
    st.warning("KZN_wards.geojson not found or unreadable. Upload a GeoJSON of wards with a 'UID' field.")
    up = st.file_uploader("Upload wards GeoJSON", type=["geojson", "json"], key="geojson_up")
    if up:
        try:
            uploads_dir = BASE_DIR / "uploads"
            uploads_dir.mkdir(parents=True, exist_ok=True)
            tmp = uploads_dir / safe_filename(up.name)
            with open(tmp, "wb") as f:
                f.write(up.read())
            return load_ward_gdf(tmp)
        except Exception as e:
            st.error("Could not parse uploaded GeoJSON: {}".format(e))
    return None

# ----------- Attribute mapping helpers (auto-fill names & municipalities) -----------
def best_field(gdf, candidates):
    existing = [c for c in candidates if c in gdf.columns]
    return existing[0] if existing else None

def build_field_map(gdf):
    # Adjust or add aliases to match your actual GeoJSON schema
    mapping = {
        "uid": best_field(gdf, ["UID", "uid", "WardUID", "WARD_UID", "WARD_ID", "WARDNO", "WARD_NO"]),
        "ward_name": best_field(gdf, ["WardName", "WARD_NAME", "Ward", "WARD", "WARD_NAM", "WARDNAME"]),
        "local_muni": best_field(gdf, ["Local_Muni", "LOCAL_MUNI", "LocalMunicipality", "LM_NAME", "MUNICNAME", "LOCAL_AUTH"]),
        "district": best_field(gdf, ["District", "DISTRICT", "DIST_NAME", "District_Muni", "DC_NAME"]),
    }
    return mapping

def get_attr(row, fld):
    try:
        return row.get(fld)
    except Exception:
        try:
            return row[fld]
        except Exception:
            return None

# ----------------- EMAIL -----------------
def email_configured():
    return bool(EMAIL_ADDRESS and EMAIL_PASSWORD)

def send_email(subject, body, to_emails, attachments):
    if not email_configured():
        st.info("Email not configured (missing EMAIL_ADDRESS or EMAIL_PASSWORD in secrets). Skipping email send.")
        return
    try:
        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = EMAIL_ADDRESS
        msg["To"] = ", ".join(to_emails)
        msg.set_content(body)
        for attachment in attachments:
            try:
                with open(attachment, "rb") as f:
                    data = f.read()
                filename = Path(attachment).name
                msg.add_attachment(data, maintype="application", subtype="octet-stream", filename=filename)
            except Exception as e:
                st.warning("Could not attach {}: {}".format(attachment, e))
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as smtp:
            smtp.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
            smtp.send_message(msg)
        st.success("Email sent to {}!".format(to_emails))
    except Exception as e:
        st.error("Failed to send email: {}".format(e))

# ----------------- SAVE RESPONSES -----------------
def append_to_master_csv(df):
    ensure_save_dir()
    df.to_csv(MASTER_CSV, mode="a", header=not MASTER_CSV.exists(), index=False)

def save_responses(responses, name, ward_uid, email, date_filled,
                   district_municipality=None, local_municipality=None, extra_info=None, ward_name=None):
    ensure_save_dir()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_filename = "{}_{}_{}".format(safe_filename(ward_uid), safe_filename(name), timestamp)
    csv_path = SAVE_DIR / "{}.csv".format(base_filename)
    pdf_path = SAVE_DIR / "{}.pdf".format(base_filename)
    docx_path = SAVE_DIR / "{}.docx".format(base_filename)

    df = pd.DataFrame(responses)
    for col in ["Hazard", "Question", "Response"]:
        if col not in df.columns:
            df[col] = ""

    df.insert(0, "Respondent Name", name)
    df.insert(1, "District Municipality", district_municipality)
    df.insert(2, "Local Municipality", local_municipality)
    df.insert(3, "UID", ward_uid)
    df.insert(4, "Ward Name", ward_name)
    df.insert(5, "Email", email)
    df.insert(6, "Extra Info", extra_info)
    df.insert(7, "Date", date_filled)
    df.to_csv(csv_path, index=False)
    append_to_master_csv(df)

    # DOCX
    doc = Document()
    doc.add_heading("KZN Hazard Risk Assessment Survey", 0)
    meta = [
        ("Name", name),
        ("District Municipality", district_municipality),
        ("Local Municipality", local_municipality),
        ("UID", ward_uid),
        ("Ward Name", ward_name),
        ("Email", email),
        ("Extra Info", extra_info),
        ("Date", date_filled),
    ]
    for k, v in meta:
        doc.add_paragraph("{}: {}".format(k, v))
    for _, row in df.iterrows():
        doc.add_paragraph("Hazard: {} | Question: {} | Response: {}".format(row["Hazard"], row["Question"], row["Response"]))
    doc.save(docx_path)

    # PDF
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", "B", 16)
    pdf.cell(200, 10, txt="KZN Hazard Risk Assessment Survey", ln=True, align="C")
    pdf.set_font("Arial", size=12)
    pdf.cell(200, 8, txt="Name: {}".format(name), ln=True)
    pdf.cell(200, 8, txt="UID: {}".format(ward_uid), ln=True)
    pdf.cell(200, 8, txt="Ward Name: {}".format(ward_name), ln=True)
    pdf.cell(200, 8, txt="Email: {}".format(email), ln=True)
    pdf.cell(200, 8, txt="Date: {}".format(date_filled), ln=True)
    pdf.ln(4)
    for _, row in df.iterrows():
        pdf.multi_cell(0, 8, txt="Hazard: {} | Question: {} | Response: {}".format(row["Hazard"], row["Question"], row["Response"]))
    pdf.output(str(pdf_path))

    return csv_path, docx_path, pdf_path

def create_zip(local_municipality, files):
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    zip_name = "{}_{}.zip".format(safe_filename(local_municipality) or "KZN", timestamp)
    zip_path = SAVE_DIR / zip_name
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zipf:
        for file in files:
            if file and Path(file).exists():
                zipf.write(file, os.path.basename(file))
    return zip_path

# ----------------- QUESTIONS -----------------
questions_with_descriptions = {
    "Has this hazard occurred in the past?": [
        "0 - Has not occurred and has no chance of occurrence",
        "1 - Has not occurred but there is real potential for occurrence",
        "2 - Has occurred but only once",
        "3 - Has occurred but only a few times or rarely",
        "4 - Has occurred regularly or at least once a year",
        "5 - Occurs multiple times during a single year",
    ],
    "How is the trend changing?": [
        "0 - Unknown / Not applicable",
        "1 - Decreasing",
        "2 - Stable",
        "3 - Marginally increasing",
        "4 - Increasing",
        "5 - Increasing rapidly",
    ],
}

capacity_questions = [
    "Sufficient staff/human resources",
    "Experience and special knowledge",
    "Equipment availability",
    "Adequate funding/budget allocation",
    "Facilities and infrastructure for response",
    "Prevention and mitigation plans",
    "Response and recovery plans",
    "Community awareness and training programs",
    "Early warning systems in place",
    "Coordination with local authorities and partners",
]

capacity_options = ["Strongly Disagree", "Disagree", "Neutral", "Agree", "Strongly Agree"]

def build_hazard_questions(hazards_to_ask):
    responses = []
    for hazard in hazards_to_ask:
        st.markdown("### {}".format(hazard))
        for q, opts in questions_with_descriptions.items():
            response = st.radio(q, opts, key="{}_{}".format(hazard, q))
            responses.append({"Hazard": hazard, "Question": q, "Response": response})
        for cq in capacity_questions:
            response = st.radio(cq, capacity_options, key="{}_{}".format(hazard, cq))
            responses.append({"Hazard": hazard, "Question": cq, "Response": response})
    return responses

# ----------------- MAP DISPLAY -----------------
def display_map(gdf):
    m = folium.Map(location=[-28.6, 31.0], zoom_start=7)
    folium.GeoJson(
        data=gdf.__geo_interface__,
        style_function=lambda x: {"fillColor": "#3186cc", "color": "black", "weight": 1, "fillOpacity": 0.35},
        highlight_function=lambda x: {"fillColor": "#ffcc00", "color": "black", "weight": 2, "fillOpacity": 0.65},
        tooltip=folium.GeoJsonTooltip(
            fields=[f for f in ["UID", "WardName", "WARD_NAME"] if f in gdf.columns] or ["UID"],
            aliases=["UID:", "Ward:", "Ward:"],
            sticky=True
        )
    ).add_to(m)
    return st_folium(m, height=700, width=1000)

def pick_feature_from_click(map_data, gdf):
    if not map_data or not map_data.get("last_clicked"):
        return None
    lng = map_data["last_clicked"].get("lng")
    lat = map_data["last_clicked"].get("lat")
    if lng is None or lat is None:
        return None
    pt = Point(lng, lat)
    try:
        sidx = gdf.sindex
        candidates = list(sidx.query(pt, predicate="intersects"))
        sub = gdf.iloc[candidates] if candidates else gdf
    except Exception:
        sub = gdf
    for _, row in sub.iterrows():
        geom = row.geometry
        if geom is not None and (geom.covers(pt) or geom.contains(pt)):
            return row
    return None

# ----------------- SURVEY -----------------
def run_survey():
    st.title("KZN Hazard Risk Assessment Survey")

    # Load data sources
    hazards = hazards_source_ui()
    gdf = wards_source_ui()
    if gdf is None:
        st.stop()

    # Build and store a field map once
    if "ward_fields" not in st.session_state:
        st.session_state["ward_fields"] = build_field_map(gdf)

    field_map = st.session_state["ward_fields"]

    # Map UI
    map_data = display_map(gdf)
    row = pick_feature_from_click(map_data, gdf)
    if row is not None:
        # Extract attributes using detected fields
        uid_f = field_map.get("uid")
        wardname_f = field_map.get("ward_name")
        lm_f = field_map.get("local_muni")
        dist_f = field_map.get("district")

        clicked_uid = get_attr(row, uid_f) if uid_f else None
        clicked_ward_name = get_attr(row, wardname_f) if wardname_f else None
        clicked_lm = get_attr(row, lm_f) if lm_f else None
        clicked_dist = get_attr(row, dist_f) if dist_f else None

        if clicked_uid:
            st.session_state["selected_ward"] = clicked_uid
        if clicked_ward_name:
            st.session_state["ward_name"] = clicked_ward_name
        if clicked_lm:
            st.session_state["local_municipality"] = clicked_lm
        if clicked_dist:
            st.session_state["district_municipality"] = clicked_dist

    # Show selection confirmation
    ward_display = st.session_state.get("selected_ward", "")
    ward_name_display = st.session_state.get("ward_name", "")
    if ward_display:
        msg = "Selected UID: {}".format(ward_display)
        if ward_name_display:
            msg = "{} | Ward: {}".format(msg, ward_name_display)
        st.success(msg)

    # Hazards selection
    st.subheader("Select Applicable Hazards")
    selected = st.multiselect("Choose hazards:", hazards, key="hazards_selected")
    custom = st.text_input("Other hazard (optional)", key="custom_hazard") if st.checkbox("Add custom hazard") else ""

    if selected or custom:
        if "active_tab" not in st.session_state:
            st.session_state.active_tab = "Respondent Info"

        if st.session_state.active_tab == "Respondent Info":
            st.subheader("Respondent Info")
            st.session_state["name"] = st.text_input("Full Name", st.session_state.get("name", ""))
            st.session_state["district_municipality"] = st.text_input(
                "District Municipality",
                st.session_state.get("district_municipality", "")
            )
            st.session_state["local_municipality"] = st.text_input(
                "Local Municipality",
                st.session_state.get("local_municipality", "")
            )
            st.session_state["final_ward"] = ward_display or st.text_input(
                "UID (if not using map)",
                st.session_state.get("final_ward", "")
            )
            st.session_state["ward_name"] = st.text_input(
                "Ward Name",
                st.session_state.get("ward_name", "")
            )
            st.session_state["today"] = st.date_input("Date", value=st.session_state.get("today", date.today()))
            st.session_state["user_email"] = st.text_input("Your Email (optional for receipt)", st.session_state.get("user_email", ""))
            st.session_state["extra_info"] = st.text_area("Any extra information to be added", st.session_state.get("extra_info", ""))

            if st.button("Go to Hazard Risk Evaluation"):
                st.session_state.active_tab = "Hazard Risk Evaluation"
                st.rerun()

        elif st.session_state.active_tab == "Hazard Risk Evaluation":
            st.subheader("Hazard Risk Evaluation")
            hazards_to_ask = selected + ([custom] if custom else [])
            with st.form("hazard_form"):
                responses = build_hazard_questions(hazards_to_ask)
                col1, col2 = st.columns(2)
                back = col1.form_submit_button("Back to Respondent Info")
                submit = col2.form_submit_button("Submit Survey")
                if back:
                    st.session_state.active_tab = "Respondent Info"
                    st.rerun()
                if submit:
                    if not st.session_state.get("name"):
                        st.error("Please fill in your name.")
                    elif not st.session_state.get("final_ward"):
                        st.error("Please select a ward on the map or enter the UID.")
                    else:
                        csv_file, doc_file, pdf_file = save_responses(
                            responses,
                            st.session_state["name"],
                            st.session_state["final_ward"],
                            st.session_state["user_email"],
                            st.session_state["today"],
                            st.session_state.get("district_municipality"),
                            st.session_state.get("local_municipality"),
                            st.session_state.get("extra_info"),
                            st.session_state.get("ward_name")
                        )
                        zip_file = create_zip(st.session_state.get("local_municipality", ""), [csv_file, doc_file, pdf_file])
                        st.session_state["files_saved"] = (csv_file, doc_file, pdf_file, zip_file)
                        st.success("Survey submitted successfully! Files saved in: {}".format(SAVE_DIR))

                        if st.session_state["user_email"]:
                            send_email(
                                "Your KZN Hazard Survey Submission",
                                "Thank you for completing the survey. Your files are attached as a ZIP archive.",
                                [st.session_state["user_email"]],
                                [zip_file]
                            )
                        if ADMIN_EMAILS:
                            send_email(
                                "New KZN Hazard Survey Submission",
                                "A new survey has been submitted. See attached ZIP file.",
                                ADMIN_EMAILS,
                                [zip_file]
                            )

        if "files_saved" in st.session_state:
            csv_file, doc_file, pdf_file, zip_file = st.session_state["files_saved"]
            st.divider()
            st.caption("Downloads")
            if csv_file and Path(csv_file).exists():
                with open(csv_file, "rb") as f:
                    st.download_button("Download CSV", f, file_name=os.path.basename(csv_file), mime="text/csv")
            if doc_file and Path(doc_file).exists():
                with open(doc_file, "rb") as f:
                    st.download_button("Download DOCX", f, file_name=os.path.basename(doc_file),
                                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            if pdf_file and Path(pdf_file).exists():
                with open(pdf_file, "rb") as f:
                    st.download_button("Download PDF", f, file_name=os.path.basename(pdf_file), mime="application/pdf")
            if zip_file and Path(zip_file).exists():
                with open(zip_file, "rb") as zf:
                    st.download_button("Download All (ZIP)", zf, file_name=os.path.basename(zip_file), mime="application/zip")

# ----------------- SIDEBAR & ROUTING -----------------
menu = st.sidebar.radio("Navigation", ["Survey", "Admin Dashboard"])

if os.path.exists(LOGO_PATH):
    st.sidebar.image(LOGO_PATH, width=180)
if os.path.exists(SRK_LOGO_PATH):
    st.sidebar.image(SRK_LOGO_PATH, width=160)

st.sidebar.markdown(
    "<small><i>Disclaimer: The software is developed by Dingaan Mahlangu and should not be used without prior permission.</i></small>",
    unsafe_allow_html=True
)

if menu == "Survey":
    if not st.session_state.get("authenticated", False):
        st.title("KZN Hazard Risk Assessment Survey - Login")
        password_protection()
        st.stop()
    run_survey()

elif menu == "Admin Dashboard":
    st.title("Admin Dashboard - KZN Hazard Survey")
    if "admin_authenticated" not in st.session_state:
        st.session_state["admin_authenticated"] = False
    if not st.session_state["admin_authenticated"]:
        admin_password = st.text_input("Enter Admin Password:", type="password")
        if st.button("Login as Admin"):
            if admin_password == ADMIN_PASSWORD:
                st.session_state["admin_authenticated"] = True
                st.success("Admin Access Granted.")
                st.rerun()
            else:
                st.error("Incorrect Admin Password.")
        st.stop()
    ensure_save_dir()
    if MASTER_CSV.exists():
        df = pd.read_csv(MASTER_CSV)
        st.dataframe(df, use_container_width=True)
        st.download_button(
            "Download CSV",
            df.to_csv(index=False).encode("utf-8"),
            file_name="all_submissions.csv",
            mime="text/csv"
        )
    else:
        st.warning("No submissions found.")
