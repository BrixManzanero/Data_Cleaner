# 🧹 Excel Cleaner → Power BI Ready

A Streamlit web app that cleans any messy Excel workbook and exports it as a clean Excel, CSV, or Power BI-ready ZIP package.

## ✨ Features

- **Upload any Excel workbook** — works with `.xlsx` and `.xlsm` files
- **Cleans structure automatically:**
  - Unmerges merged cells
  - Removes empty rows and columns
  - Auto-detects and flattens multi-level headers
- **Cleans values:**
  - Replaces `DATA NOT AVAILABLE`, `N/A`, `-` with blank
  - Converts `90.7K` → `90700`, `1.2M` → `1200000`
  - Strips currency symbols (`₱190,498.04` → `190498.04`)
  - Parses percentage strings (`-18.80%` → `-0.188`)
  - Standardises dates to `YYYY-MM-DD`
- **4 export formats:**
  - 📊 Formatted Excel workbook (`.xlsx`)
  - 📄 Single sheet CSV
  - 🗜️ All sheets as ZIP of CSVs
  - ⚡ Power BI Package (sanitised column names + Data Dictionary + README)

---

## 🚀 Deploy to Streamlit Community Cloud (Free)

### Step 1 — Upload to GitHub

1. Go to [github.com](https://github.com) and log in
2. Click **New repository** (top right `+` button)
3. Name it e.g. `excel-cleaner`
4. Set it to **Public**
5. Click **Create repository**
6. Upload all files from this ZIP:
   - `app.py`
   - `requirements.txt`
   - `README.md`
   - `.streamlit/config.toml`

   > **Tip:** Use the **"uploading an existing file"** link on the GitHub repo page,
   > or use GitHub Desktop if you prefer a drag-and-drop interface.

### Step 2 — Deploy on Streamlit Cloud

1. Go to [share.streamlit.io](https://share.streamlit.io)
2. Sign in with your GitHub account
3. Click **New app**
4. Fill in:
   - **Repository:** `your-username/excel-cleaner`
   - **Branch:** `main`
   - **Main file path:** `app.py`
5. Click **Deploy!**

That's it — your app will be live at a public URL in about 2 minutes.

---

## 📁 File Structure

```
excel-cleaner/
├── app.py                  ← Main Streamlit app
├── requirements.txt        ← Python dependencies
├── README.md               ← This file
└── .streamlit/
    └── config.toml         ← Theme and upload size settings
```

---

## 🔁 How to Update the App

1. Edit `app.py` on GitHub (click the file → pencil icon)
2. Commit the change
3. Streamlit Cloud redeploys automatically within seconds

---

## 📦 Requirements

All dependencies are in `requirements.txt` — Streamlit Cloud installs them automatically. No manual setup needed.

```
streamlit
pandas
numpy
openpyxl
xlsxwriter
xlrd
```
