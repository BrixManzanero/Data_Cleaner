import streamlit as st
import pandas as pd
import numpy as np
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io, re, copy, zipfile
from datetime import datetime

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Excel Cleaner → Power BI",
    page_icon="🧹",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Styles ────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
.stApp { background-color: #f5f7fa; }
.header-bar {
    background: linear-gradient(135deg, #1e3a5f 0%, #2d6a9f 100%);
    color: white; padding: 22px 28px; border-radius: 12px;
    margin-bottom: 24px; display: flex; align-items: center; gap: 16px;
}
.header-bar h1 { margin: 0; font-size: 1.8rem; font-weight: 700; }
.header-bar p  { margin: 4px 0 0; font-size: 0.9rem; opacity: 0.85; }
.metric-card {
    background: white; border-radius: 10px; padding: 16px 20px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.07); border-left: 4px solid #2d6a9f;
}
.metric-card .lbl { font-size: 0.78rem; color: #64748b; text-transform: uppercase;
    letter-spacing: 0.05em; margin-bottom: 4px; }
.metric-card .val { font-size: 1.6rem; font-weight: 700; color: #1e3a5f; }
.metric-card .sub { font-size: 0.78rem; color: #94a3b8; margin-top: 2px; }
.section-title { font-size: 0.88rem; font-weight: 600; color: #475569;
    text-transform: uppercase; letter-spacing: 0.06em; margin: 20px 0 10px; }
.sheet-pill { display: inline-block; background: #e0f0ff; color: #1e3a5f;
    border-radius: 999px; padding: 3px 12px; font-size: 0.78rem;
    font-weight: 600; margin: 3px 4px 3px 0; }
.pbi-badge { display: inline-block; background: #f0c30f; color: #1e1e1e;
    border-radius: 6px; padding: 2px 10px; font-size: 0.76rem;
    font-weight: 700; letter-spacing: 0.04em; margin-left: 8px; }
.export-card {
    background: white; border-radius: 10px; padding: 16px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.07); margin-bottom: 8px; height: 100%;
}
.log-box { background: #1e293b; color: #94a3b8; border-radius: 8px;
    padding: 14px 16px; font-family: monospace; font-size: 0.8rem;
    max-height: 260px; overflow-y: auto; line-height: 1.7; }
.log-ok   { color: #4ade80; }
.log-warn { color: #facc15; }
.log-info { color: #60a5fa; }
.pbi-step { background: white; border-radius: 10px; padding: 14px 18px;
    border-left: 4px solid #f0c30f; margin-bottom: 10px;
    box-shadow: 0 1px 4px rgba(0,0,0,0.06); }
.pbi-step .step-num { font-size: 0.72rem; font-weight: 700; color: #f0c30f;
    text-transform: uppercase; letter-spacing: 0.08em; }
.pbi-step .step-title { font-weight: 700; color: #1e3a5f; margin: 2px 0 4px; }
.pbi-step .step-body { font-size: 0.85rem; color: #475569; }
.stDownloadButton > button {
    background: linear-gradient(135deg, #1e3a5f, #2d6a9f) !important;
    color: white !important; border: none !important; border-radius: 8px !important;
    font-weight: 600 !important; width: 100%;
}
section[data-testid="stSidebar"] { background: #1e293b !important; }
section[data-testid="stSidebar"] * { color: #e2e8f0 !important; }
section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 {
    color: #94a3b8 !important; font-size: 0.78rem !important;
    text-transform: uppercase; letter-spacing: 0.06em; }
</style>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# CLEANING HELPERS
# ══════════════════════════════════════════════════════════════════════════════
def unmerge_and_fill(ws):
    for merged in list(ws.merged_cells.ranges):
        mr, mc, xr, xc = merged.min_row, merged.min_col, merged.max_row, merged.max_col
        val = ws.cell(mr, mc).value
        ws.unmerge_cells(str(merged))
        for r in range(mr, xr + 1):
            for c in range(mc, xc + 1):
                ws.cell(r, c).value = val

def read_sheet_raw(ws):
    return [list(row) for row in ws.iter_rows(values_only=True)]

def drop_empty_rows_cols(data):
    if not data:
        return data
    data = [r for r in data if any(v is not None and str(v).strip() != '' for v in r)]
    if not data:
        return data
    n = max(len(r) for r in data)
    keep = [c for c in range(n) if any(c < len(r) and r[c] is not None and str(r[c]).strip() != '' for r in data)]
    return [[r[c] if c < len(r) else None for c in keep] for r in data]

def parse_abbrev(val):
    if not isinstance(val, str):
        return val
    m = re.match(r'^([\-\+]?\s*[\d,]+\.?\d*)\s*([KkMmBb]?)$', val.strip())
    if m:
        try:
            n = float(m.group(1).replace(',','').replace(' ',''))
            s = m.group(2).upper()
            if s == 'K': n *= 1_000
            elif s == 'M': n *= 1_000_000
            elif s == 'B': n *= 1_000_000_000
            return n
        except:
            return val
    return val

_CUR = re.compile(r'[₱$€£¥₩,\s]')
def parse_currency(val):
    if not isinstance(val, str) or not any(c in val for c in '₱$€£¥₩'):
        return val
    c = _CUR.sub('', val).replace('-','').strip()
    try:
        return float(c) if c not in ('', '.') else 0
    except:
        return val

def parse_pct(val, to_decimal):
    if isinstance(val, str) and val.strip().endswith('%'):
        try:
            n = float(val.strip()[:-1])
            return n / 100 if to_decimal else n
        except:
            return val
    return val

_DNA = {'DATA NOT AVAILABLE','N/A','NA','#N/A','-','–','—',''}

def clean_cell(val, opts):
    if val is None:
        return None
    if isinstance(val, str):
        v = val.strip()
        if opts['replace_dna'] and v.upper() in _DNA:
            return None
        if opts['parse_currency']:
            v2 = parse_currency(v)
            if v2 != v: return v2
        if opts['parse_pct']:
            v2 = parse_pct(v, opts['pct_decimal'])
            if v2 != v: return v2
        if opts['parse_abbrev']:
            v2 = parse_abbrev(v)
            if v2 != v: return v2
        return v if v != '' else None
    return val

def build_headers(raw_rows, opts):
    if not raw_rows:
        return [], 0
    n_cols = max((len(r) for r in raw_rows), default=1)
    if not opts['auto_headers']:
        return [f'Column_{i+1}' for i in range(n_cols)], 0

    def _is_date_str(v):
        return isinstance(v, str) and bool(re.match(r'^\d{4}[-/]\d{2}', v.strip()))

    def _row_type(row):
        nn = [v for v in row if v is not None and str(v).strip() not in ('', 'None')]
        if not nn:
            return 'empty'
        n_str   = sum(1 for v in nn if isinstance(v, str))
        n_num   = sum(1 for v in nn if isinstance(v, (int, float)))
        n_date  = sum(1 for v in nn if _is_date_str(v))
        density = len(nn) / n_cols
        # Sparse row: few cells covering <25% of columns (label/title row)
        if density < 0.25 and len(nn) <= 3 and n_num == 0:
            return 'title'
        # Single unique value repeated across many columns
        # — happens when unmerge_and_fill expands a merged title cell
        unique_vals = set(str(v) for v in nn)
        if len(unique_vals) == 1 and n_num == 0 and density > 0.4:
            return 'title'
        # Any numeric or date value → data row
        if n_num > 0 or n_date > 0:
            return 'data'
        # String-only row → header candidate
        if n_str == len(nn):
            return 'header'
        return 'data'

    header_start, header_end = None, 0
    for i, row in enumerate(raw_rows[:15]):
        rtype = _row_type(row)
        if rtype in ('empty', 'title'):
            if header_start is None:
                continue    # still in preamble, skip
            else:
                break       # headers started then went blank — stop
        if rtype == 'header':
            if header_start is None:
                header_start = i
            header_end = i + 1
        elif rtype == 'data':
            break

    if header_start is None:
        return [f'Column_{i+1}' for i in range(n_cols)], 0

    hrows    = raw_rows[header_start:header_end]
    data_idx = header_end
    n        = max(len(r) for r in hrows)
    headers  = []
    for c in range(n):
        parts = []
        for r in hrows:
            v = r[c] if c < len(r) else None
            if v is not None and str(v).strip():
                parts.append(str(v).strip())
        headers.append(' | '.join(dict.fromkeys(parts)) if parts else f'Col_{c+1}')
    seen, unique = {}, []
    for h in headers:
        if h in seen:
            seen[h] += 1; unique.append(f'{h}.{seen[h]}')
        else:
            seen[h] = 0; unique.append(h)
    return unique, data_idx

def clean_sheet(ws, opts, log):
    name = ws.title
    if opts['unmerge']:
        n = len(list(ws.merged_cells.ranges))
        if n:
            unmerge_and_fill(ws)
            log.append(f'<span class="log-ok">✓</span> [{name}] Unmerged {n} range(s)')
    raw = read_sheet_raw(ws)
    before = len(raw)
    raw = drop_empty_rows_cols(raw)
    if before - len(raw):
        log.append(f'<span class="log-info">→</span> [{name}] Removed {before - len(raw)} empty row(s)/col(s)')
    if not raw:
        log.append(f'<span class="log-warn">⚠</span> [{name}] Empty after cleaning')
        return pd.DataFrame()
    headers, d_start = build_headers(raw, opts)
    data_rows = raw[d_start:]
    if not data_rows:
        return pd.DataFrame(columns=headers)
    dna_count = 0
    cleaned = []
    for row in data_rows:
        cr = []
        for v in row:
            cv = clean_cell(v, opts)
            if v is not None and cv is None and opts['replace_dna']:
                dna_count += 1
            cr.append(cv)
        cleaned.append(cr)
    if dna_count:
        log.append(f'<span class="log-ok">✓</span> [{name}] Cleared {dna_count} placeholder(s)')
    n = len(headers)
    cleaned = [r + [None]*(n-len(r)) if len(r)<n else r[:n] for r in cleaned]
    df = pd.DataFrame(cleaned, columns=headers)
    if opts['format_dates']:
        for col in df.columns:
            if df[col].apply(lambda x: isinstance(x, datetime)).any():
                df[col] = df[col].apply(
                    lambda x: x.strftime('%Y-%m-%d') if isinstance(x, datetime) and pd.notna(x) else x
                )
    b = len(df)
    df = df.dropna(how='all')
    if len(df) < b:
        log.append(f'<span class="log-info">→</span> [{name}] Dropped {b-len(df)} all-null row(s)')
    log.append(f'<span class="log-ok">✓</span> [{name}] Done → {len(df)} rows × {len(df.columns)} cols')
    return df

# ══════════════════════════════════════════════════════════════════════════════
# POWER BI HELPERS
# ══════════════════════════════════════════════════════════════════════════════
def pbi_sanitize_col(name: str) -> str:
    """Make a column name Power BI / M-query friendly."""
    s = str(name).strip()
    # Replace common separators with underscore
    s = re.sub(r'[\s\-|/\\\.]+', '_', s)
    # Remove remaining special characters
    s = re.sub(r'[^\w]', '', s)
    # Collapse multiple underscores
    s = re.sub(r'_+', '_', s).strip('_')
    # Must not start with a digit
    if s and s[0].isdigit():
        s = 'Col_' + s
    return s or 'Column'

def pbi_infer_types(df: pd.DataFrame) -> pd.DataFrame:
    """Try to cast columns to their best Power BI-friendly dtype."""
    df = df.copy()
    for col in df.columns:
        series = df[col].dropna()
        if series.empty:
            continue
        # Already numeric — try to downcast float→int where all values are whole
        if pd.api.types.is_numeric_dtype(df[col]):
            try:
                if pd.to_numeric(df[col], errors='coerce').dropna().apply(lambda x: x % 1 == 0).all():
                    df[col] = pd.to_numeric(df[col], errors='coerce').round().astype('Int64')
            except Exception:
                pass
            continue
        # Try numeric conversion on string/object columns
        try:
            conv = pd.to_numeric(df[col], errors='coerce')
            if conv.notna().sum() / max(len(series), 1) >= 0.8:
                df[col] = conv
                continue
        except Exception:
            pass
        # Try date conversion
        try:
            dconv = pd.to_datetime(df[col], errors='coerce', dayfirst=False)
            if dconv.notna().sum() / max(len(series), 1) >= 0.8:
                df[col] = dconv.dt.strftime('%Y-%m-%d')
                continue
        except Exception:
            pass
        # Keep as clean string
        df[col] = df[col].fillna('').astype(str).str.strip().replace('nan', '').replace('None', '')
    return df

def pbi_prepare(df: pd.DataFrame, table_name: str) -> pd.DataFrame:
    """Full Power BI preparation pipeline for one DataFrame."""
    df = df.copy()
    # Rename columns
    new_cols = {}
    for col in df.columns:
        new_cols[col] = pbi_sanitize_col(col)
    # Deduplicate
    seen = {}
    final_cols = []
    for c in new_cols.values():
        if c in seen:
            seen[c] += 1
            final_cols.append(f'{c}_{seen[c]}')
        else:
            seen[c] = 0
            final_cols.append(c)
    df.columns = final_cols
    # Drop fully-null columns
    df = df.dropna(axis=1, how='all')
    # Infer types
    df = pbi_infer_types(df)
    return df

def build_data_dictionary(sheets: dict) -> pd.DataFrame:
    """Create a metadata table describing every column in every table."""
    rows = []
    for tname, df in sheets.items():
        for col in df.columns:
            series = df[col].dropna()
            dtype  = str(df[col].dtype)
            sample = series.iloc[0] if not series.empty else ''
            null_pct = round(df[col].isna().sum() / max(len(df), 1) * 100, 1)
            rows.append({
                'Table_Name':    tname,
                'Column_Name':   col,
                'Data_Type':     dtype,
                'Non_Null_Count':int(series.count()),
                'Null_Pct':      null_pct,
                'Sample_Value':  str(sample)[:80],
                'Unique_Values': int(df[col].nunique(dropna=True)),
            })
    return pd.DataFrame(rows)

# ══════════════════════════════════════════════════════════════════════════════
# EXCEL WRITER
# ══════════════════════════════════════════════════════════════════════════════
def write_clean_excel(sheets_data: dict) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='xlsxwriter') as writer:
        wb = writer.book
        hdr = wb.add_format({'bold':True,'bg_color':'#1e3a5f','font_color':'#FFFFFF',
                              'border':1,'border_color':'#2d6a9f','align':'center',
                              'valign':'vcenter','font_name':'Arial','font_size':10})
        cel = wb.add_format({'font_name':'Arial','font_size':10,'border':1,
                              'border_color':'#e2e8f0','valign':'vcenter'})
        alt = wb.add_format({'font_name':'Arial','font_size':10,'border':1,
                              'border_color':'#e2e8f0','bg_color':'#f0f7ff','valign':'vcenter'})
        num = wb.add_format({'font_name':'Arial','font_size':10,'border':1,
                              'border_color':'#e2e8f0','num_format':'#,##0.##',
                              'align':'right','valign':'vcenter'})
        nma = wb.add_format({'font_name':'Arial','font_size':10,'border':1,
                              'border_color':'#e2e8f0','bg_color':'#f0f7ff',
                              'num_format':'#,##0.##','align':'right','valign':'vcenter'})
        pct = wb.add_format({'font_name':'Arial','font_size':10,'border':1,
                              'border_color':'#e2e8f0','num_format':'0.00%',
                              'align':'right','valign':'vcenter'})
        for sname, df in sheets_data.items():
            if df.empty: continue
            safe = sname[:31]
            df.to_excel(writer, sheet_name=safe, index=False, startrow=0)
            ws = writer.sheets[safe]
            for ci, cn in enumerate(df.columns):
                ml = max(len(str(cn)),
                         df[cn].apply(lambda x: len(str(x)) if x is not None else 0).max() if len(df) else 0)
                ws.set_column(ci, ci, min(ml + 4, 50))
                ws.write(0, ci, cn, hdr)
            for ri in range(len(df)):
                er, ia = ri + 1, (ri % 2 == 1)
                for ci, cn in enumerate(df.columns):
                    v = df.iloc[ri, ci]
                    try:
                        is_null = pd.isna(v)
                    except:
                        is_null = v is None
                    if is_null:
                        ws.write_blank(er, ci, None, alt if ia else cel)
                    elif isinstance(v, (int, float)):
                        is_pct = any(k in cn.lower() for k in ['rate','ratio','growth','pct','percent','%'])
                        ws.write_number(er, ci, v, pct if (is_pct and -10 < v < 10) else (nma if ia else num))
                    else:
                        ws.write(er, ci, str(v) if v is not None else '', alt if ia else cel)
            ws.freeze_panes(1, 0)
    return buf.getvalue()

# ══════════════════════════════════════════════════════════════════════════════
# POWER BI ZIP WRITER
# ══════════════════════════════════════════════════════════════════════════════
def write_pbi_zip(pbi_sheets: dict, stem: str) -> bytes:
    """
    ZIP containing:
      - one CSV per table (PBI-ready column names + types)
      - _DataDictionary.csv  (metadata for all tables)
      - _README.txt          (how to load into Power BI)
    """
    dd = build_data_dictionary(pbi_sheets)
    readme = f"""HOW TO LOAD INTO POWER BI
==========================
Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}
Source file: {stem}

STEPS
-----
1. Open Power BI Desktop
2. Home → Get Data → Text/CSV
3. Browse to the extracted folder and select each CSV file
4. Click "Transform Data" → verify column types → Close & Apply
5. (Optional) Use the _DataDictionary.csv to understand each table

TABLE SUMMARY
-------------
"""
    for tname, df in pbi_sheets.items():
        readme += f"  • {tname}.csv  →  {len(df):,} rows × {len(df.columns)} columns\n"

    readme += """
TIPS FOR POWER BI
-----------------
• Dates are formatted as YYYY-MM-DD — Power BI will auto-detect them
• Currency values are plain numbers (no ₱ symbols)
• K/M abbreviations have been expanded to full numbers
• % columns ending in 'rate'/'ratio'/'growth' are stored as decimals (0.046 = 4.6%)
• Null cells are blank — no placeholder text

BUILDING RELATIONSHIPS
----------------------
If multiple tables share a common field (e.g. Month, Date, Platform),
use Power BI's Model view to draw relationships between them.
"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for tname, df in pbi_sheets.items():
            safe = re.sub(r'[^\w\-]', '_', tname)
            zf.writestr(f"{safe}.csv", df.to_csv(index=False, encoding='utf-8-sig'))
        zf.writestr('_DataDictionary.csv', dd.to_csv(index=False, encoding='utf-8-sig'))
        zf.writestr('_README.txt', readme)
    buf.seek(0)
    return buf.getvalue()

# ══════════════════════════════════════════════════════════════════════════════
# UI
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("""
<div class="header-bar">
    <div style="font-size:2.2rem">🧹</div>
    <div>
        <h1>Excel Cleaner <span style="font-size:1rem;opacity:0.7;font-weight:400">→ Power BI Ready</span></h1>
        <p>Upload any Excel workbook — clean it, preview it, export as Excel / CSV / Power BI package.</p>
    </div>
</div>
""", unsafe_allow_html=True)

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🛠️ Cleaning Options")
    st.markdown("---")
    st.markdown("### Structure")
    opt_unmerge     = st.checkbox("Unmerge merged cells",               value=True)
    opt_autoheaders = st.checkbox("Auto-detect & merge headers",        value=True)
    st.markdown("### Values")
    opt_replace_dna = st.checkbox("Replace 'DATA NOT AVAILABLE'",       value=True)
    opt_abbrev      = st.checkbox("Parse abbreviated numbers (K/M/B)",  value=True)
    opt_currency    = st.checkbox("Parse currency values (₱ $ €)",      value=True)
    opt_pct         = st.checkbox("Parse percentage strings (%)",       value=True)
    opt_pct_decimal = st.checkbox("→ % as decimal (4.6% → 0.046)",     value=True)
    opt_dates       = st.checkbox("Format dates as YYYY-MM-DD",         value=True)
    st.markdown("### Sheet Selection")
    opt_all_sheets  = st.checkbox("Process all sheets",                  value=True)
    st.markdown("---")
    st.markdown("### ⚡ Power BI Mode")
    opt_pbi = st.checkbox("Enable Power BI export", value=True,
                          help="Sanitises column names, infers types, creates a Data Dictionary and README.")
    if opt_pbi:
        st.info("Power BI export will produce a ready-to-load ZIP with CSVs + metadata.")
    st.markdown("---")
    st.markdown("### ℹ️ About")
    st.markdown("Works with **any** Excel workbook — not tied to any specific file or sheet names.")

# ── Upload ────────────────────────────────────────────────────────────────────
uploaded_file = st.file_uploader(
    "Drop your Excel workbook here (.xlsx, .xlsm)",
    type=['xlsx','xlsm','xls'],
    help="Any Excel file — multiple sheets, any structure."
)

if uploaded_file is None:
    st.markdown("""
    <div style="background:white;border-radius:12px;padding:48px;text-align:center;
                box-shadow:0 2px 8px rgba(0,0,0,0.07);margin-top:20px;">
        <div style="font-size:3rem;margin-bottom:16px;">📂</div>
        <div style="font-size:1.1rem;font-weight:600;color:#1e3a5f;margin-bottom:8px;">
            Upload any Excel workbook to get started
        </div>
        <div style="color:#64748b;font-size:0.9rem;">
            Fully flexible — works with any file, any number of sheets
        </div>
        <div style="margin-top:20px;display:flex;justify-content:center;gap:20px;flex-wrap:wrap;">
            <div style="background:#f0f7ff;border-radius:8px;padding:10px 18px;font-size:0.82rem;color:#1e3a5f;">
                🧹 Clean structure
            </div>
            <div style="background:#f0f7ff;border-radius:8px;padding:10px 18px;font-size:0.82rem;color:#1e3a5f;">
                📊 Export Excel
            </div>
            <div style="background:#f0f7ff;border-radius:8px;padding:10px 18px;font-size:0.82rem;color:#1e3a5f;">
                📄 Export CSV
            </div>
            <div style="background:#fff8e1;border-radius:8px;padding:10px 18px;font-size:0.82rem;color:#7c5c00;">
                ⚡ Power BI ZIP
            </div>
        </div>
    </div>""", unsafe_allow_html=True)
    st.stop()

# ── Load workbook ─────────────────────────────────────────────────────────────
file_bytes = uploaded_file.read()
try:
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
except Exception as e:
    st.error(f"Could not open workbook: {e}")
    st.stop()

sheet_names = wb.sheetnames
selected_sheets = sheet_names if opt_all_sheets else st.multiselect(
    "Select sheets to clean", options=sheet_names, default=sheet_names)
if not selected_sheets:
    st.warning("Select at least one sheet.")
    st.stop()

pills = "".join(f'<span class="sheet-pill">{s}</span>' for s in selected_sheets)
st.markdown(f'<div class="section-title">📋 Sheets detected ({len(selected_sheets)})</div>', unsafe_allow_html=True)
st.markdown(pills, unsafe_allow_html=True)

# ── Cleaning options dict ─────────────────────────────────────────────────────
opts = dict(unmerge=opt_unmerge, auto_headers=opt_autoheaders,
            replace_dna=opt_replace_dna, parse_abbrev=opt_abbrev,
            parse_currency=opt_currency, parse_pct=opt_pct,
            pct_decimal=opt_pct_decimal, format_dates=opt_dates)

# ── Run cleaning ──────────────────────────────────────────────────────────────
if 'cleaned' not in st.session_state or st.button("♻️  Re-run Cleaning", use_container_width=True):
    log, cleaned = [], {}
    bar = st.progress(0, text="Cleaning sheets…")
    for i, sname in enumerate(selected_sheets):
        cleaned[sname] = clean_sheet(wb[sname], opts, log)
        bar.progress((i+1)/len(selected_sheets), text=f"Cleaned: {sname}")
    bar.empty()
    st.session_state['cleaned'] = cleaned
    st.session_state['log']     = log

cleaned = st.session_state['cleaned']
log     = st.session_state.get('log', [])
non_empty = {k: v for k, v in cleaned.items() if not v.empty}
stem = uploaded_file.name.rsplit('.', 1)[0]

# ── Metrics ───────────────────────────────────────────────────────────────────
st.markdown('<div class="section-title">📊 Summary</div>', unsafe_allow_html=True)
c1, c2, c3, c4 = st.columns(4)
with c1:
    st.markdown(f"""<div class="metric-card">
        <div class="lbl">Sheets Processed</div>
        <div class="val">{len(non_empty)}</div>
        <div class="sub">of {len(selected_sheets)} selected</div></div>""", unsafe_allow_html=True)
with c2:
    tr = sum(len(v) for v in non_empty.values())
    st.markdown(f"""<div class="metric-card">
        <div class="lbl">Total Rows</div>
        <div class="val">{tr:,}</div>
        <div class="sub">after cleaning</div></div>""", unsafe_allow_html=True)
with c3:
    tc = sum(len(v.columns) for v in non_empty.values())
    st.markdown(f"""<div class="metric-card">
        <div class="lbl">Total Columns</div>
        <div class="val">{tc}</div>
        <div class="sub">across all sheets</div></div>""", unsafe_allow_html=True)
with c4:
    st.markdown(f"""<div class="metric-card">
        <div class="lbl">Source File</div>
        <div class="val" style="font-size:0.95rem">{uploaded_file.name}</div>
        <div class="sub">{round(len(file_bytes)/1024, 1)} KB</div></div>""", unsafe_allow_html=True)

# ── Tabs ──────────────────────────────────────────────────────────────────────
tab_prev, tab_dict, tab_log = st.tabs(["📄 Preview", "🗂️ Data Dictionary", "📋 Cleaning Log"])

with tab_prev:
    if not non_empty:
        st.info("No data to preview.")
    else:
        sel = st.selectbox("Sheet", list(non_empty.keys()))
        df_prev = non_empty[sel]
        st.markdown(f'<span class="sheet-pill">{sel}</span>'
                    f'<span style="color:#64748b;font-size:0.85rem;margin-left:8px;">'
                    f'{len(df_prev):,} rows × {len(df_prev.columns)} cols</span>',
                    unsafe_allow_html=True)
        st.dataframe(df_prev.head(100), use_container_width=True, height=400)
        if len(df_prev) > 100:
            st.caption(f"Showing first 100 of {len(df_prev):,} rows.")

with tab_dict:
    if not non_empty:
        st.info("No data available.")
    else:
        if opt_pbi:
            pbi_sheets_preview = {k: pbi_prepare(v, k) for k, v in non_empty.items()}
        else:
            pbi_sheets_preview = non_empty
        dd = build_data_dictionary(pbi_sheets_preview)
        st.markdown("Every column across all cleaned sheets — useful for building Power BI relationships.")
        st.dataframe(dd, use_container_width=True, height=400)

with tab_log:
    if log:
        st.markdown(f'<div class="log-box">{"<br>".join(log)}</div>', unsafe_allow_html=True)
    else:
        st.info("No log entries.")

# ── Export Section ────────────────────────────────────────────────────────────
st.markdown('<div class="section-title">⬇️ Export Cleaned Data</div>', unsafe_allow_html=True)

if not non_empty:
    st.warning("No cleaned data to export.")
    st.stop()

col_xl, col_csv1, col_csvz, col_pbi = st.columns(4)

# 1. Excel workbook
with col_xl:
    st.markdown("""<div class="export-card" style="border-top:3px solid #1e3a5f;">
        <div style="font-weight:700;color:#1e3a5f;margin-bottom:4px;">📊 Excel Workbook</div>
        <div style="font-size:0.78rem;color:#64748b;">All sheets in one formatted .xlsx — frozen headers, alternating rows, auto-fit columns.</div>
    </div>""", unsafe_allow_html=True)
    try:
        xls = write_clean_excel(non_empty)
        st.download_button("⬇️  Download .xlsx", data=xls,
                           file_name=f"{stem}_cleaned.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           use_container_width=True, key="dl_xl")
    except Exception as e:
        st.error(str(e))

# 2. Single sheet CSV
with col_csv1:
    st.markdown("""<div class="export-card" style="border-top:3px solid #2d6a9f;">
        <div style="font-weight:700;color:#1e3a5f;margin-bottom:4px;">📄 Single Sheet CSV</div>
        <div style="font-size:0.78rem;color:#64748b;">Pick one sheet and download it as a UTF-8 .csv file (Excel-compatible).</div>
    </div>""", unsafe_allow_html=True)
    chosen = st.selectbox("Sheet to export", list(non_empty.keys()),
                          key="csv_pick", label_visibility="collapsed")
    csv_b = non_empty[chosen].to_csv(index=False).encode('utf-8-sig')
    safe_s = re.sub(r'[^\w\-]', '_', chosen)
    st.download_button("⬇️  Download .csv", data=csv_b,
                       file_name=f"{stem}_{safe_s}.csv", mime="text/csv",
                       use_container_width=True, key="dl_csv")

# 3. All sheets ZIP
with col_csvz:
    st.markdown("""<div class="export-card" style="border-top:3px solid #3b82f6;">
        <div style="font-weight:700;color:#1e3a5f;margin-bottom:4px;">🗜️ All Sheets ZIP</div>
        <div style="font-size:0.78rem;color:#64748b;">Every sheet as its own .csv, bundled into one ZIP file.</div>
    </div>""", unsafe_allow_html=True)
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for sn, df in non_empty.items():
            safe = re.sub(r'[^\w\-]', '_', sn)
            zf.writestr(f"{stem}_{safe}.csv", df.to_csv(index=False, encoding='utf-8-sig'))
    zbuf.seek(0)
    st.download_button("⬇️  Download .zip", data=zbuf.getvalue(),
                       file_name=f"{stem}_all_sheets.zip", mime="application/zip",
                       use_container_width=True, key="dl_zip")

# 4. Power BI ZIP
with col_pbi:
    st.markdown("""<div class="export-card" style="border-top:3px solid #f0c30f;background:#fffdf0;">
        <div style="font-weight:700;color:#7c5c00;margin-bottom:4px;">
            ⚡ Power BI Package
            <span class="pbi-badge">PBI READY</span>
        </div>
        <div style="font-size:0.78rem;color:#64748b;">
            Sanitised column names, inferred types, Data Dictionary + README.
            Just unzip and load into Power BI.
        </div>
    </div>""", unsafe_allow_html=True)
    if opt_pbi:
        pbi_sheets = {re.sub(r'[^\w\-]', '_', k): pbi_prepare(v, k) for k, v in non_empty.items()}
        pbi_zip = write_pbi_zip(pbi_sheets, stem)
        st.download_button("⚡  Download Power BI ZIP", data=pbi_zip,
                           file_name=f"{stem}_PowerBI.zip", mime="application/zip",
                           use_container_width=True, key="dl_pbi")
    else:
        st.info("Enable **Power BI Mode** in the sidebar to unlock this export.")

# ── Power BI Workflow Guide ───────────────────────────────────────────────────
st.markdown('<div class="section-title">⚡ How to Load into Power BI</div>', unsafe_allow_html=True)

with st.expander("Step-by-step Power BI workflow — click to expand", expanded=False):
    col_g1, col_g2 = st.columns(2)
    with col_g1:
        st.markdown("""
<div class="pbi-step">
    <div class="step-num">Step 1</div>
    <div class="step-title">Download the Power BI ZIP</div>
    <div class="step-body">Click <b>⚡ Download Power BI ZIP</b> above.
    Unzip it to a folder — you'll find one CSV per sheet plus a Data Dictionary.</div>
</div>
<div class="pbi-step">
    <div class="step-num">Step 2</div>
    <div class="step-title">Open Power BI Desktop</div>
    <div class="step-body">Go to <b>Home → Get Data → Text/CSV</b>.
    Select the first CSV file. Repeat for each table you need.</div>
</div>
<div class="pbi-step">
    <div class="step-num">Step 3</div>
    <div class="step-title">Verify in Power Query</div>
    <div class="step-body">Click <b>Transform Data</b>. Check that
    date columns show as Date, numbers as Decimal/Whole Number.
    If needed, right-click a column → <b>Change Type</b>.</div>
</div>
<div class="pbi-step">
    <div class="step-num">Step 4</div>
    <div class="step-title">Close & Apply</div>
    <div class="step-body">Click <b>Close & Apply</b> in Power Query.
    All your cleaned tables are now loaded as datasets in Power BI.</div>
</div>
""", unsafe_allow_html=True)
    with col_g2:
        st.markdown("""
<div class="pbi-step">
    <div class="step-num">Step 5</div>
    <div class="step-title">Build Relationships (Model View)</div>
    <div class="step-body">Go to the <b>Model</b> tab (left sidebar icon).
    Drag shared columns between tables — e.g. connect a <b>Date</b> or
    <b>Month</b> column across your revenue, ads, and follower tables.</div>
</div>
<div class="pbi-step">
    <div class="step-num">Step 6</div>
    <div class="step-title">Create Visuals</div>
    <div class="step-body">Switch to <b>Report</b> view. Use the Fields pane
    on the right to drag columns onto the canvas —
    line charts for trends, bar charts for comparisons,
    card visuals for KPIs.</div>
</div>
<div class="pbi-step">
    <div class="step-num">Step 7</div>
    <div class="step-title">Refresh When Data Updates</div>
    <div class="step-body">When your source Excel changes, just re-run
    the cleaner, replace the CSVs in your folder, then click
    <b>Home → Refresh</b> in Power BI — your visuals update automatically.</div>
</div>
<div class="pbi-step" style="border-left-color:#2d6a9f;">
    <div class="step-num" style="color:#2d6a9f;">Tip</div>
    <div class="step-title">Use the _DataDictionary.csv</div>
    <div class="step-body">Open the Data Dictionary in Excel to understand
    every column — its type, null %, and a sample value — before building
    your relationships and measures.</div>
</div>
""", unsafe_allow_html=True)
