# KZN_CoGTA_Survey

Interactive Streamlit app for ward-level **Hazard Risk Assessment** in KwaZulu-Natal.  
Features include a Folium map with click-to-autofill (UID, Ward Name, Municipalities), fast data entry (grid editor), and export to CSV / DOCX / PDF with optional email receipts.

## Quick links
- **Main app file:** `hazard_survey_app.py`
- **GeoJSON fields expected:** `UID`, `NAMECODE`, `GRID_ID`, `MUNICNAME`, `DISTRICT_N`
- **Excel hazards sheet:** `RiskAssessmentTool.xlsm` (sheet: `Hazard information`, hazards in first column)

---

## Features
- 🗺️ Map with simplified geometry for speed (tunable in sidebar).
- ⚡ Compact table input (toggle) to speed up many responses.
- 📨 Optional email of a ZIP (CSV/DOCX/PDF) to respondent + admins.
- 🧰 Admin dashboard to view/download all submissions.
- 🧹 Session controls (New respondent / Clear ALL state).
- 🔧 Environment panel shows installed package versions.

---

## Project structure
