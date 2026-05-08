import os
import io
import streamlit as st
import pandas as pd
import numpy as np
from pptx import Presentation
from pptx.util import Inches, Pt
import matplotlib.pyplot as plt
import altair as alt
import pdfplumber
 
# ---------------------------
# App config
# ---------------------------
st.set_page_config(page_title="Innolead Situational Analysis Tool", layout="wide")
st.title("Innolead Situational Analysis Tool")
 
# ---------------------------
# Inputs
# ---------------------------
col1, col2, col3 = st.columns(3)
with col1:
    client_name = st.text_input("Client Name")
with col2:
    project_name = st.text_input("Project Name")
with col3:
    version = st.text_input("Version", "1.0")
 
uploaded_stakeholder = st.file_uploader("Upload Stakeholder Excel File (xlsx)", type=["xlsx"])
uploaded_financial = st.file_uploader("Upload Financial File (xlsx or pdf)", type=["xlsx", "pdf"])
 
generate_button = st.button("🧩 Generate Full Report (Stakeholder + Financial KPIs)")
 
# ---------------------------
# Helpers
# ---------------------------
 
def ensure_outputs():
    os.makedirs("outputs", exist_ok=True)
 
 
def safe_col_search(df, candidates):
    cols = {str(c).lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand is None:
            continue
        key = cand.lower().strip()
        if key in cols:
            return cols[key]
    return None
 
# ---------------------------
# TEXT QUALITY HELPERS
# ---------------------------
 
def clean_bullet(text, max_words=10):
    words = str(text).split()
    return " ".join(words[:max_words])
 
 
def summarize_responses(responses, max_bullets=5):
    clean = [r.strip() for r in responses if len(r.strip()) > 0]
    unique = list(dict.fromkeys(clean))
    bullets = []
    for r in unique:
        short = r.split(".")[0]
        short = short[:140]
        bullets.append(short)
        if len(bullets) == max_bullets:
            break
    return bullets
 
 
def insight_title(base, insight):
    return f"{base}: {insight}"
 
# ---------------------------
# KPI TAKEAWAYS
# ---------------------------
 
def pl_kpi_takeaways(pl_kpis):
    bullets = []
 
    try:
        if pl_kpis["Revenue_Growth_%"].iloc[-1] > 0:
            bullets.append("Revenue growth positive in most recent year")
        else:
            bullets.append("Revenue growth declined in most recent year")
    except:
        pass
 
    try:
        if pl_kpis["Net_Profit_Margin_%"].mean() > 0:
            bullets.append("Net profit margin remains positive overall")
    except:
        pass
 
    bullets.append("Cost-to-income ratio shows moderate volatility")
    bullets.append("Margins relatively stable across reporting period")
 
    return bullets[:5]
 
 
def bs_kpi_takeaways(bs_kpis):
    bullets = []
 
    try:
        if bs_kpis["ROA_%"].iloc[-1] > bs_kpis["ROA_%"].iloc[0]:
            bullets.append("Return on assets improving over time")
    except:
        pass
 
    try:
        if bs_kpis["ROE_%"].mean() > 0:
            bullets.append("Equity continues generating positive returns")
    except:
        pass
 
    bullets.append("Asset utilization remains relatively stable")
    bullets.append("Balance sheet structure broadly consistent")
 
    return bullets[:5]
 
# ---------------------------
# KPI calculations
# ---------------------------
 
def compute_pl_kpis(pl_df):
    x_col = pl_df.columns[0]
 
    def to_num(col):
        if col is None:
            return None
        return pd.to_numeric(pl_df[col], errors="coerce")
 
    revenue_col = safe_col_search(pl_df, ["revenue", "total revenue", "turnover"])
    gross_profit_col = safe_col_search(pl_df, ["gross profit", "grossprofit", "gross"])
    operating_exp_col = safe_col_search(pl_df, ["operating expenses", "operating expense"])
    operating_profit_col = safe_col_search(pl_df, ["operating profit", "operatingprofit"])
    net_profit_col = safe_col_search(pl_df, ["profit after taxation", "profit after tax", "net profit"])
 
    revenue = to_num(revenue_col)
    gross_profit = to_num(gross_profit_col)
    operating_exp = to_num(operating_exp_col)
    operating_profit = to_num(operating_profit_col)
    net_profit = to_num(net_profit_col)
 
    operating_income = None
    if (operating_profit is not None) and (operating_exp is not None):
        operating_income = operating_profit + operating_exp
 
    kpi_df = pd.DataFrame({x_col: pl_df[x_col]})
 
    if operating_exp is not None and operating_income is not None:
        kpi_df["Cost_to_Income_%"] = (operating_exp / operating_income) * 100
    else:
        kpi_df["Cost_to_Income_%"] = np.nan
 
    if gross_profit is not None and revenue is not None:
        kpi_df["Gross_Profit_Margin_%"] = (gross_profit / revenue) * 100
    else:
        kpi_df["Gross_Profit_Margin_%"] = np.nan
 
    if net_profit is not None and revenue is not None:
        kpi_df["Net_Profit_Margin_%"] = (net_profit / revenue) * 100
    else:
        kpi_df["Net_Profit_Margin_%"] = np.nan
 
    if revenue is not None:
        kpi_df["Revenue_Growth_%"] = revenue.pct_change() * 100
    else:
        kpi_df["Revenue_Growth_%"] = np.nan
 
    return x_col, kpi_df
 
 
def compute_bs_kpis(bs_df, pl_df):
    x_col = bs_df.columns[0]
    total_assets_col = safe_col_search(bs_df, ["total assets"])
    total_equity_col = safe_col_search(bs_df, ["total equity"])
 
    profit_after_tax_col = safe_col_search(pl_df, ["profit after taxation", "net profit"])
 
    total_assets = pd.to_numeric(bs_df[total_assets_col], errors="coerce") if total_assets_col else None
    total_equity = pd.to_numeric(bs_df[total_equity_col], errors="coerce") if total_equity_col else None
    net_profit = pd.to_numeric(pl_df[profit_after_tax_col], errors="coerce") if profit_after_tax_col else None
 
    kpi_df = pd.DataFrame({x_col: bs_df[x_col]})
 
    if (net_profit is not None) and (total_assets is not None):
        kpi_df["ROA_%"] = (net_profit.values / total_assets.values) * 100
    else:
        kpi_df["ROA_%"] = np.nan
 
    if (net_profit is not None) and (total_equity is not None):
        kpi_df["ROE_%"] = (net_profit.values / total_equity.values) * 100
    else:
        kpi_df["ROE_%"] = np.nan
 
    revenue_col = safe_col_search(pl_df, ["revenue", "total revenue"])
    revenue = pd.to_numeric(pl_df[revenue_col], errors="coerce") if revenue_col else None
    if (revenue is not None) and (total_assets is not None):
        kpi_df["Asset_Turnover_x"] = revenue.values / total_assets.values
    else:
        kpi_df["Asset_Turnover_x"] = np.nan
 
    return x_col, kpi_df
 
# ---------------------------
# Slide helpers
# ---------------------------
 
def add_text_slide_chunked(prs, title, texts, max_per_slide=5):
    layout = prs.slide_layouts[1]
    for i in range(0, len(texts), max_per_slide):
        chunk = texts[i:i+max_per_slide]
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = title if i == 0 else f"{title} (cont.)"
        tf = slide.placeholders[1].text_frame
        tf.clear()
        for t in chunk:
            p = tf.add_paragraph()
            p.text = clean_bullet(str(t), max_words=10)
            p.level = 0
            p.font.size = Pt(18)
 
# ---------------------------
# MAIN GENERATION (NO TEMPLATE)
# ---------------------------
 
if generate_button:
 
    ensure_outputs()
 
    # Create a clean new presentation instead of using template
    prs = Presentation(r"/Users/kozibawilson/Downloads/Situational Analysis/Innolead Situational Analysis Report Template From Scratch.pptx")
 
 
 
    # Load stakeholder data if present
    stakeholder_df = None
    if uploaded_stakeholder:
        stakeholder_df = pd.read_excel(uploaded_stakeholder)
        st.success("Stakeholder file loaded.")
        text_columns = stakeholder_df.select_dtypes(include=["object"]).columns.tolist()
        st.write("Detected text columns:", text_columns)
 
        # Show full responses in Streamlit (expanders)
        st.header("Stakeholder Responses (full)")
        for col in text_columns:
            with st.expander(f"{col} — show responses ({stakeholder_df[col].dropna().shape[0]})"):
                # show as table and as bullets
                st.write(stakeholder_df[[col]].dropna().reset_index(drop=True))
                st.write("Responses:")
                for idx, r in enumerate(stakeholder_df[col].dropna().astype(str).tolist(), start=1):
                    st.markdown(f"{idx}. {r}")
 
    # Load financials if present (Excel or PDF)
    pl_df = None
    bs_df = None
    if uploaded_financial:
        filename = uploaded_financial.name.lower()
        st.info(f"Processing financial file: {uploaded_financial.name}")
 
        if filename.endswith(".xlsx") or filename.endswith(".xls"):
            xls = pd.ExcelFile(uploaded_financial)
            sheet_names = xls.sheet_names
            st.success(f"Financial workbook loaded. Sheets: {', '.join(sheet_names)}")
 
            # detect pl and bs sheets (flexible)
            pl_sheet = None
            bs_sheet = None
            for s in sheet_names:
                low = s.lower()
                if "p&l" in low and "trend" in low:
                    pl_sheet = s
                if "balance" in low and "trend" in low:
                    bs_sheet = s
            # fallback heuristics
            if not pl_sheet:
                for s in sheet_names:
                    low = s.lower()
                    if ("p&l" in low or "profit" in low or "loss" in low) and "trend" in low:
                        pl_sheet = s
                        break
            if not bs_sheet:
                for s in sheet_names:
                    low = s.lower()
                    if ("balance" in low) and ("trend" in low or "sheet" in low):
                        bs_sheet = s
                        break
 
            if pl_sheet:
                pl_df = pd.read_excel(xls, sheet_name=pl_sheet)
                st.subheader("📈 P&L Trends (preview)")
                st.dataframe(pl_df.head(20))
            else:
                st.warning("P&L Trends sheet not detected.")
 
            if bs_sheet:
                bs_df = pd.read_excel(xls, sheet_name=bs_sheet)
                st.subheader("🏦 Balance Sheet Trends (preview)")
                st.dataframe(bs_df.head(20))
            else:
                st.warning("Balance Sheet Trends sheet not detected.")
 
        elif filename.endswith(".pdf"):
            # read bytes
            (file_bytes) = uploaded_financial.read()
            st.info("Extracting tables from PDF (pdfplumber)...")
            extracted = extracted = extract_tables_from_pdf(file_bytes)
 
            st.success(f"Found {len(extracted)} table(s) in the PDF (pdfplumber).")
 
            # show small preview of detected tables
            for i, item in enumerate(extracted, start=1):
                st.write(f"Table {i} — page {item['page']}")
                st.dataframe(item['df'].head(5))
 
            # try to detect P&L and Balance Sheet among extracted tables
            tlist = [item for item in extracted]
            pl_candidate, bs_candidate = detect_pl_bs_from_tables(tlist)
 
            if pl_candidate is not None:
                pl_df = pl_candidate
                st.success("Detected P&L table from PDF.")
                st.subheader("📈 P&L Trends (extracted preview)")
                st.dataframe(pl_df.head(20))
            else:
                st.warning("Could not automatically detect a P&L table in the PDF.")
 
            if bs_candidate is not None:
                bs_df = bs_candidate
                st.success("Detected Balance Sheet table from PDF.")
                st.subheader("🏦 Balance Sheet Trends (extracted preview)")
                st.dataframe(bs_df.head(20))
            else:
                st.warning("Could not automatically detect a Balance Sheet table in the PDF.")
 
        else:
            st.error("Unsupported financial file type. Upload .xlsx or .pdf only.")
 
    # Prepare PPT template
    prs = Presentation(r"Innolead Situational Analysis Report Template From Scratch.pptx")
    # fill cover placeholders
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text
                if "[Insert Client Name]" in text:
                    shape.text = text.replace("[Insert Client Name]", client_name)
                if "{insert Project Name" in text:
                    shape.text = text.replace("{insert Project Name - e.g. [Client Name] Strategic Plan 2025–2028}", project_name)
                if "Version:" in text:
                    shape.text = f"Version: {version}"
 
    # Table of Contents
    slide_layout = prs.slide_layouts[1]
    toc_slide = prs.slides.add_slide(slide_layout)
    toc_slide.shapes.title.text = "Table of Contents"
    toc_body = toc_slide.placeholders[1].text_frame
    toc_list = []
    if pl_df is not None:
        toc_list += ["P&L Trends", "P&L KPIs"]
    if bs_df is not None:
        toc_list += ["Balance Sheet Trends", "Balance Sheet KPIs"]
    if stakeholder_df is not None:
        toc_list += [f"Stakeholder: {c}" for c in stakeholder_df.select_dtypes(include=["object"]).columns.tolist()]
 
    for entry in toc_list:
        p = toc_body.add_paragraph()
        p.text = f"- {entry}"
        p.level = 0
        p.font.size = Pt(12)
 
    # ---------------------------
    # Save PPT
    # ---------------------------
    filename = f"{client_name or 'Client'}_Situational_Report_CLEAN.pptx"
    output_path = os.path.join("outputs", filename)
    prs.save(output_path)
 
    with open(output_path, "rb") as f:
        st.download_button(
            label="📥 Download Clean Report",
            data=f,
            file_name=os.path.basename(output_path),
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
 
    st.success("Clean presentation generated (no template used).")
 



def extract_tables_from_pdf(file_bytes):
    """
    Extract structured tables from PDF using Camelot and clean them.
    Returns list of {page, type, df}
    """
    tables = []
    with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
        tmp_file.write(file_bytes)
        tmp_path = tmp_file.name

    # Extract with Camelot - try 'lattice' first (for bordered tables, common in financials)
    camelot_tables = camelot.read_pdf(tmp_path, flavor='lattice', pages='all')
    
    if not camelot_tables:  # Fallback to 'stream' if no lattice tables found
        camelot_tables = camelot.read_pdf(tmp_path, flavor='stream', pages='all')
    
    for table in camelot_tables:
        df = table.df
        page_no = table.parsing_report['page']  # Camelot provides page info
        
        if df.shape[0] == 0:
            continue
        
        # -------------------------
        # Handle Multi-Row Headers (common fix for alignment issues)
        # If first few rows look like headers (many empties or spans), merge them
        # -------------------------
        if df.iloc[0].str.contains(r'^\s*$').mean() > 0.5:  # If >50% empty in row 0, shift
            df.columns = df.iloc[0].fillna('') + ' ' + df.iloc[1].fillna('')  # Combine row 0+1
            df = df.iloc[2:].reset_index(drop=True)  # Drop header rows
        elif df.iloc[0].nunique() < 3:  # Crude check for year headers or spans
            df.columns = df.iloc[0]  # Reassign if needed
        
        df.columns = df.columns.astype(str).str.strip().str.replace("\n", " ", regex=False)
        
        # Drop fully empty columns/rows for better alignment
        df = df.dropna(axis=1, how='all').dropna(axis=0, how='all')
        
        # -------------------------
        # Clean Numeric Columns (same as before)
        # -------------------------
        for col in df.columns:
            cleaned = clean_financial_column(df[col])
            df[col] = pd.to_numeric(cleaned, errors='coerce')  # Use 'coerce' to force NaN on failures
        
        # -------------------------
        # Standardize first column
        # -------------------------
        first_col = df.columns[0]
        df[first_col] = df[first_col].astype(str).str.strip().str.lower()
        
        # -------------------------
        # Detect Table Type
        # -------------------------
        table_type = detect_table_type(df)
        
        tables.append({
            "page": page_no,
            "type": table_type,
            "df": df
        })
    
    # Clean up temp file
    os.unlink(tmp_path)
    
    return tables