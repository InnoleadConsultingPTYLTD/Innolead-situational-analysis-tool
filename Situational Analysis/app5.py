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
import camelot 
import tempfile
import re
 
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
 
 
# =====================================================
# PDF TABLE EXTRACTION + CLEANING + CLASSIFICATION
# =====================================================
 
def clean_financial_column(series):
    """Clean financial values like 1,234 or (500) into numeric."""
    def clean_value(val):
        if pd.isna(val) or val is None:
            return np.nan
        
        val_str = str(val).strip()
        
        # If empty or just whitespace, return NaN
        if not val_str or val_str == '':
            return np.nan
        
        # If it's clearly a text header/label, keep it as is
        if any(word in val_str.lower() for word in ['baseline', 'upside', 'downside', 'scenario', 'year', 'gdp', 'rate', 'policy']):
            return val_str
        
        # Clean numeric values
        val_str = val_str.replace(',', '')
        val_str = val_str.replace('(', '-')
        val_str = val_str.replace(')', '')
        
        # Try to convert to numeric
        try:
            return float(val_str)
        except:
            # If conversion fails, return original string
            return val_str
    
    return series.apply(clean_value)
 
 
def normalize_table_rows(table):
    """Normalize raw pdfplumber table into clean DataFrame."""
    if not table:
        return None
        
    rows = [
        row for row in table
        if row and any(cell is not None and str(cell).strip() != "" for cell in row)
    ]
 
    if not rows:
        return None
 
    max_cols = max(len(r) for r in rows)
 
    normalized = []
    for r in rows:
        r = [cell if cell is not None else "" for cell in r]
        if len(r) < max_cols:
            r = r + [""] * (max_cols - len(r))
        elif len(r) > max_cols:
            r = r[:max_cols]
        normalized.append([str(c).strip() for c in r])
 
    # First row as headers
    headers = normalized[0]
    
    # If headers are empty, create generic ones
    headers = [h if h.strip() else f"Column_{i}" for i, h in enumerate(headers)]
    
    # Create DataFrame from remaining rows
    if len(normalized) > 1:
        df = pd.DataFrame(normalized[1:], columns=headers)
    else:
        return None
 
    # Clean column names
    df.columns = [
        str(c).strip().replace("\n", " ").replace("  ", " ") if str(c).strip() else f"Column_{i}"
        for i, c in enumerate(df.columns)
    ]
 
    return df
 
 
def detect_table_type(df):
    """Detect whether table is P&L or Balance Sheet."""
    if df is None or df.empty:
        return "Other"
    
    pl_keywords = {
        "revenue", "sales", "turnover", "income", "gross profit", 
        "operating profit", "net profit", "profit after tax", 
        "profit before tax", "cost of sales", "cost of goods sold",
        "ebitda", "ebit", "operating income", "net income"
    }
 
    bs_keywords = {
        "total assets", "total liabilities", "total equity",
        "current assets", "non-current assets", "fixed assets",
        "current liabilities", "non-current liabilities",
        "share capital", "retained earnings", "shareholders equity",
        "cash and cash equivalents", "inventory", "accounts receivable"
    }
 
    # Combine entire table text
    table_text = " ".join(
        df.astype(str)
        .apply(lambda col: " ".join(col.str.lower()))
        .values
    ).lower()
 
    pl_score = sum(1 for k in pl_keywords if k in table_text)
    bs_score = sum(1 for k in bs_keywords if k in table_text)
 
    if pl_score > bs_score and pl_score > 0:
        return "Profit & Loss"
    elif bs_score > 0:
        return "Balance Sheet"
    else:
        return "Other"
 
 

def detect_pl_bs_from_tables(tables):
    """Extract first detected P&L and Balance Sheet tables."""
   
    pl_candidate = None
    bs_candidate = None
 
    for item in tables:
        if item["type"] == "Profit & Loss" and pl_candidate is None:
            pl_candidate = item["df"]
        elif item["type"] == "Balance Sheet" and bs_candidate is None:
            bs_candidate = item["df"]
 
    return pl_candidate, bs_candidate
 
 
def extract_tables_from_pdf(file_bytes):
    """
    Hybrid PDF extraction:
    1) Try Camelot (best for financial tables)
    2) Fallback to pdfplumber if Camelot finds nothing
    Returns list of {page, type, df}
    """
    tables = []

    with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
        tmp_file.write(file_bytes)
        tmp_path = tmp_file.name

    # --------------------------
    # 1) Try Camelot first
    # --------------------------
    try:
        st.info("Trying Camelot extraction (lattice method)...")
        camelot_tables = camelot.read_pdf(tmp_path, flavor='lattice', pages='all')

        if not camelot_tables or len(camelot_tables) == 0:
            st.info("Lattice method found no tables, trying stream method...")
            camelot_tables = camelot.read_pdf(tmp_path, flavor='stream', pages='all')

        if camelot_tables and len(camelot_tables) > 0:
            st.success(f"Camelot found {len(camelot_tables)} table(s)")
            
            for idx, table in enumerate(camelot_tables):
                df = table.df.copy()
                page_no = table.page
                
                st.write(f"Processing Camelot table {idx+1} from page {page_no}")
                st.write(f"Raw shape: {df.shape}")
                st.dataframe(df.head())

                if df is None or df.shape[0] == 0:
                    continue

                # Use first row as header
                df.columns = df.iloc[0]
                df = df[1:].reset_index(drop=True)

                # Clean column names
                df.columns = [
                    str(c).strip().replace("\n", " ").replace("  ", " ") if str(c).strip() else f"Column_{i}"
                    for i, c in enumerate(df.columns)
                ]
                
                # Handle duplicate columns
                cols = []
                seen = {}
                for col in df.columns:
                    if col in seen:
                        seen[col] += 1
                        cols.append(f"{col}_{seen[col]}")
                    else:
                        seen[col] = 0
                        cols.append(col)
                df.columns = cols

                # Clean data - but DON'T force everything to numeric
                for col_idx in range(len(df.columns)):
                    df.iloc[:, col_idx] = clean_financial_column(df.iloc[:, col_idx])

                # Detect table type
                table_type = detect_table_type(df)
                
                st.write(f"Detected type: {table_type}")

                tables.append({
                    "page": page_no,
                    "type": table_type,
                    "df": df
                })

    except Exception as e:
        st.warning(f"Camelot extraction failed: {str(e)}")
        print("Camelot extraction failed:", e)

    # --------------------------
    # 2) Fallback → pdfplumber
    # --------------------------
    if not tables:
        st.info("Falling back to pdfplumber extraction...")
        try:
            with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
                for page_no, page in enumerate(pdf.pages, start=1):
                    raw_tables = page.extract_tables()
                    if not raw_tables:
                        continue

                    st.write(f"Found {len(raw_tables)} raw table(s) on page {page_no}")

                    for table_idx, t in enumerate(raw_tables):
                        df = normalize_table_rows(t)
                        
                        if df is None or df.shape[0] == 0 or df.shape[1] == 0:
                            st.write(f"Skipping empty table {table_idx+1} on page {page_no}")
                            continue
                        
                        st.write(f"Table {table_idx+1} shape: {df.shape}")
                        st.dataframe(df.head())
                        
                        # Handle duplicate columns
                        cols = []
                        seen = {}
                        for col in df.columns:
                            if col in seen:
                                seen[col] += 1
                                cols.append(f"{col}_{seen[col]}")
                            else:
                                seen[col] = 0
                                cols.append(col)
                        df.columns = cols
                        
                        # Drop fully empty columns
                        df = df.dropna(axis=1, how='all')
                        
                        # Clean data - but DON'T force everything to numeric
                        for col_idx in range(len(df.columns)):
                            df.iloc[:, col_idx] = clean_financial_column(df.iloc[:, col_idx])
                        
                        # Detect table type
                        table_type = detect_table_type(df)
                        
                        st.write(f"Detected type: {table_type}")
                        
                        tables.append({
                            "page": page_no,
                            "type": table_type,
                            "df": df
                        })
                        
        except Exception as e:
            st.error(f"pdfplumber extraction failed: {str(e)}")
            print("pdfplumber extraction failed:", e)

    # Clean up temp file
    try:
        os.unlink(tmp_path)
    except:
        pass
    
    return tables
 
 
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
    """Return the first matching column name from candidates (case-insensitive), or None."""
    cols = {str(c).lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand is None:
            continue
        key = cand.lower().strip()
        if key in cols:
            return cols[key]
    return None
 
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
 
    # Operating Income estimate: OperatingProfit + OperatingExpenses (if both present)
    operating_income = None
    if (operating_profit is not None) and (operating_exp is not None):
        operating_income = operating_profit + operating_exp
 
    kpi_df = pd.DataFrame({x_col: pl_df[x_col]})
 
    # Cost-to-Income Ratio: Operating Expenses / Operating Income *100
    if operating_exp is not None and operating_income is not None:
        kpi_df["Cost_to_Income_%"] = (operating_exp / operating_income) * 100
    else:
        kpi_df["Cost_to_Income_%"] = np.nan
 
    # Gross Profit Margin: Gross Profit / Revenue *100
    if gross_profit is not None and revenue is not None:
        kpi_df["Gross_Profit_Margin_%"] = (gross_profit / revenue) * 100
    else:
        kpi_df["Gross_Profit_Margin_%"] = np.nan
 
    # Net Profit Margin: Profit After Taxation / Revenue *100
    if net_profit is not None and revenue is not None:
        kpi_df["Net_Profit_Margin_%"] = (net_profit / revenue) * 100
    else:
        kpi_df["Net_Profit_Margin_%"] = np.nan
 
    # Revenue Growth Rate: percent change YoY on Revenue
    if revenue is not None:
        kpi_df["Revenue_Growth_%"] = revenue.pct_change() * 100
    else:
        kpi_df["Revenue_Growth_%"] = np.nan
 
    return x_col, kpi_df
 
def compute_bs_kpis(bs_df, pl_df):
    x_col = bs_df.columns[0]
    total_assets_col = safe_col_search(bs_df, ["total assets", "totalasset"])
    total_equity_col = safe_col_search(bs_df, ["total equity"])
 
    profit_after_tax_col = safe_col_search(pl_df, ["profit after taxation", "profit after tax", "net profit"])
 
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
 
def plot_and_save_line(x, series, title, ylabel, filename):
    plt.figure(figsize=(10,4.5))
    for name, vals in series.items():
        plt.plot(x, vals, marker='o', label=name)
    plt.title(title)
    plt.xlabel("Year")
    plt.ylabel(ylabel)
    plt.grid(axis='y', linestyle='--', alpha=0.5)
    plt.legend()
    plt.tight_layout()
    plt.savefig(filename)
    plt.close()
 
def add_text_slide_chunked(prs, title, texts, max_per_slide=8):
    """Add one or more slides for title with texts (list). Chunk to max_per_slide per slide."""
    layout = prs.slide_layouts[1]  # title + content
    for i in range(0, len(texts), max_per_slide):
        chunk = texts[i:i+max_per_slide]
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = title if i == 0 else f"{title} (cont.)"
        tf = slide.placeholders[1].text_frame
        tf.clear()
        for t in chunk:
            p = tf.add_paragraph()
            p.text = str(t)
            p.level = 0
            p.font.size = Pt(12)
 

    
# ---------------------------
# Main
# ---------------------------
if generate_button:
 
    ensure_outputs()
 
    # Template path - update this to match your actual template location
    template_path = "Innolead Situational Analysis Report Template From Scratch.pptx"
    
    # Check if template exists
    if not os.path.exists(template_path):
        st.error(f"Template not found at: {template_path}")
        st.info("Please update the template path in the code or place the template in the current directory.")
        st.stop()
    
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
            file_bytes = uploaded_financial.read()
            st.info("Extracting tables from PDF...")
            
            with st.spinner("Processing PDF..."):
                extracted = extract_tables_from_pdf(file_bytes)
 
            st.success(f"Found {len(extracted)} table(s) in the PDF.")
 
            # Show preview of all detected tables
            st.header("Extracted Tables Preview")
            for i, item in enumerate(extracted, start=1):
                with st.expander(f"Table {i} — page {item['page']}, type: {item['type']}"):
                    st.dataframe(item['df'])
 
            # try to detect P&L and Balance Sheet among extracted tables
            pl_candidate, bs_candidate = detect_pl_bs_from_tables(extracted)
 
            if pl_candidate is not None:
                pl_df = pl_candidate
                st.success("✅ Detected P&L table from PDF.")
                st.subheader("📈 P&L Trends (extracted)")
                st.dataframe(pl_df)
            else:
                st.warning("⚠️ Could not automatically detect a P&L table in the PDF.")
 
            if bs_candidate is not None:
                bs_df = bs_candidate
                st.success("✅ Detected Balance Sheet table from PDF.")
                st.subheader("🏦 Balance Sheet Trends (extracted)")
                st.dataframe(bs_df)
            else:
                st.warning("⚠️ Could not automatically detect a Balance Sheet table in the PDF.")
 
        else:
            st.error("Unsupported financial file type. Upload .xlsx or .pdf only.")
 
    # Prepare PPT template
    prs = Presentation(template_path)
    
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
    # Financial visuals & KPIs (display + save + pptx)
    # ---------------------------
    if pl_df is not None:
        year_col = pl_df.columns[0]
 
        candidates_pl = {
            "Revenue": ["Revenue", "revenue"],
            "Operating Profit": ["Operating Profit", "OperatingProfit", "Operating profit"],
            "Profit After Taxation": ["Profit After Taxation", "Profit After Tax", "profit after tax"]
        }
        plot_cols = {}
        for label, cands in candidates_pl.items():
            found = safe_col_search(pl_df, cands)
            if found:
                plot_cols[label] = pd.to_numeric(pl_df[found], errors="coerce")
 
        if plot_cols:
            # Altair interactive
            st.subheader("P&L Trends (interactive)")
            pl_chart_df = pd.DataFrame({year_col: pl_df[year_col]})
            for k, v in plot_cols.items():
                pl_chart_df[k] = v
            pl_melt = pl_chart_df.melt(id_vars=year_col, var_name="Metric", value_name="Amount")
            pl_chart = alt.Chart(pl_melt).mark_line(point=True).encode(
                x=alt.X(f"{year_col}:O"),
                y="Amount:Q",
                color="Metric:N",
                tooltip=[year_col, "Metric", "Amount"]
            ).interactive()
            st.altair_chart(pl_chart, use_container_width=True)
 
            # save static for PPT
            ensure_outputs()
            pl_chart_path = os.path.join("outputs", "pl_trends.png")
            plot_and_save_line(pl_df[year_col], plot_cols, "P&L Trends: Revenue & Profit", "Amount", pl_chart_path)
 
            slide = prs.slides.add_slide(prs.slide_layouts[5])
            slide.shapes.title.text = "P&L Trends"
            slide.shapes.add_picture(pl_chart_path, Inches(1), Inches(1.4), width=Inches(8))
 
        # compute and show PL KPIs
        x_col, pl_kpis = compute_pl_kpis(pl_df)
        pl_kpis_plot = pl_kpis.rename(columns={x_col: "Year"})
        st.subheader("P&L KPI Trends (interactive)")
        melt = pl_kpis_plot.melt(id_vars="Year", var_name="KPI", value_name="Value").dropna(subset=["Value"])
        if not melt.empty:
            kpi_chart = alt.Chart(melt).mark_line(point=True).encode(
                x=alt.X("Year:O"),
                y=alt.Y("Value:Q"),
                color="KPI:N",
                tooltip=["Year", "KPI", "Value"]
            ).interactive().properties(height=300)
            st.altair_chart(kpi_chart, use_container_width=True)
 
        # save combined image for PPT
        ensure_outputs()
        kpi_img = os.path.join("outputs", "pl_kpis.png")
        fig, axes = plt.subplots(2,2, figsize=(10,7))
        axes = axes.flatten()
        axes[0].plot(pl_kpis[x_col], pl_kpis["Cost_to_Income_%"], marker='o'); axes[0].set_title("Cost-to-Income Ratio (%)")
        axes[1].plot(pl_kpis[x_col], pl_kpis["Gross_Profit_Margin_%"], marker='o'); axes[1].set_title("Gross Profit Margin (%)")
        axes[2].plot(pl_kpis[x_col], pl_kpis["Net_Profit_Margin_%"], marker='o'); axes[2].set_title("Net Profit Margin (%)")
        axes[3].plot(pl_kpis[x_col], pl_kpis["Revenue_Growth_%"], marker='o'); axes[3].set_title("Revenue Growth Rate (%)")
        for ax in axes:
            ax.set_xlabel("Year"); ax.grid(axis='y', linestyle='--', alpha=0.4)
        plt.tight_layout()
        fig.savefig(kpi_img); plt.close(fig)
 
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = "P&L KPIs Overview"
        slide.shapes.add_picture(kpi_img, Inches(0.6), Inches(1.2), width=Inches(9))
 
    # Balance Sheet
    if bs_df is not None:
        year_col_bs = bs_df.columns[0]
        total_assets_col = safe_col_search(bs_df, ["Total assets", "Total Assets", "total assets"])
        total_equity_col = safe_col_search(bs_df, ["Total Equity", "Total equity", "total equity"])
        total_liab_col = safe_col_search(bs_df, ["Total Liabilities", "Total liabilities", "total liabilities"])
 
        plot_cols_bs = {}
        if total_assets_col:
            plot_cols_bs["Total assets"] = pd.to_numeric(bs_df[total_assets_col], errors="coerce")
        if total_equity_col:
            plot_cols_bs["Total Equity"] = pd.to_numeric(bs_df[total_equity_col], errors="coerce")
        if total_liab_col:
            plot_cols_bs["Total Liabilities"] = pd.to_numeric(bs_df[total_liab_col], errors="coerce")
 
        if plot_cols_bs:
            st.subheader("Balance Sheet Trends (interactive)")
            bs_chart_df = pd.DataFrame({year_col_bs: bs_df[year_col_bs]})
            for k,v in plot_cols_bs.items():
                bs_chart_df[k] = v
            bs_melt = bs_chart_df.melt(id_vars=year_col_bs, var_name="Metric", value_name="Amount")
            bs_chart = alt.Chart(bs_melt).mark_line(point=True).encode(
                x=alt.X(f"{year_col_bs}:O"),
                y="Amount:Q",
                color="Metric:N",
                tooltip=[year_col_bs, "Metric", "Amount"]
            ).interactive()
            st.altair_chart(bs_chart, use_container_width=True)
 
            bs_chart_path = os.path.join("outputs", "bs_trends.png")
            plot_and_save_line(bs_df[year_col_bs], plot_cols_bs, "Balance Sheet Trends", "Amount", bs_chart_path)
            slide = prs.slides.add_slide(prs.slide_layouts[5])
            slide.shapes.title.text = "Balance Sheet Trends"
            slide.shapes.add_picture(bs_chart_path, Inches(1), Inches(1.4), width=Inches(8))
 
        # compute and show BS KPIs (requires pl_df)
        if pl_df is not None:
            x_col_bs, bs_kpis = compute_bs_kpis(bs_df, pl_df)
            st.subheader("Balance Sheet KPI Trends (interactive)")
            bs_kpis_plot = bs_kpis.rename(columns={x_col_bs: "Year"})
            bs_melt = bs_kpis_plot.melt(id_vars="Year", var_name="KPI", value_name="Value").dropna(subset=["Value"])
            if not bs_melt.empty:
                bs_kpi_chart = alt.Chart(bs_melt).mark_line(point=True).encode(
                    x=alt.X("Year:O"),
                    y=alt.Y("Value:Q"),
                    color="KPI:N",
                    tooltip=["Year","KPI","Value"]
                ).interactive().properties(height=300)
                st.altair_chart(bs_kpi_chart, use_container_width=True)
 
            bs_kpi_img = os.path.join("outputs", "bs_kpis.png")
            fig, axes = plt.subplots(3,1, figsize=(9,9))
            axes[0].plot(bs_kpis[x_col_bs], bs_kpis["ROA_%"], marker='o'); axes[0].set_title("Return on Assets (ROA) %")
            axes[1].plot(bs_kpis[x_col_bs], bs_kpis["ROE_%"], marker='o'); axes[1].set_title("Return on Equity (ROE) %")
            axes[2].plot(bs_kpis[x_col_bs], bs_kpis["Asset_Turnover_x"], marker='o'); axes[2].set_title("Asset Turnover (Revenue / Total Assets)")
            for ax in axes:
                ax.set_xlabel("Year"); ax.grid(axis='y', linestyle='--', alpha=0.4)
            plt.tight_layout()
            fig.savefig(bs_kpi_img); plt.close(fig)
 
            slide = prs.slides.add_slide(prs.slide_layouts[5])
            slide.shapes.title.text = "Balance Sheet KPIs Overview"
            slide.shapes.add_picture(bs_kpi_img, Inches(0.6), Inches(1.2), width=Inches(9))
        else:
            st.warning("P&L sheet not found; some Balance Sheet KPIs require P&L numbers (net profit / revenue).")
 
    # ---------------------------
    # Stakeholder slides: include every response (distinct)
    # Chunk long lists to multiple slides to preserve readability
    # ---------------------------
    if stakeholder_df is not None:
        for col in stakeholder_df.select_dtypes(include=["object"]).columns:
            responses = stakeholder_df[col].dropna().astype(str).tolist()
            if responses:
                # Add an initial slide title then chunked slides with responses
                add_text_slide_chunked(prs, f"{col}", responses, max_per_slide=10)
 
    # ---------------------------
    # Save & Download
    # ---------------------------
    ensure_outputs()
    filename = f"{client_name or 'Client'}_Situational_Financial_Report_final.pptx"
    output_path = os.path.join("outputs", filename)
    prs.save(output_path)
 
    with open(output_path, "rb") as f:
        st.download_button(
            label="📥 Download Report",
            data=f,
            file_name=os.path.basename(output_path),
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
 
    st.success(f"✅ Report generated and saved to {output_path}")