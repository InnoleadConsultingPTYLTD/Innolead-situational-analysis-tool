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
 
def extract_tables_from_pdf_advanced(file_bytes):
    """
    Advanced PDF extraction with better table structure handling.
    """
    tables = []
    
    with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
        tmp_file.write(file_bytes)
        tmp_path = tmp_file.name
    
    try:
        # Try pdfplumber with better settings
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page_no, page in enumerate(pdf.pages, start=1):
                st.write(f"--- Processing Page {page_no} ---")
                
                # Extract tables with explicit settings
                table_settings = {
                    "vertical_strategy": "lines",
                    "horizontal_strategy": "lines",
                    "intersection_tolerance": 3,
                }
                
                raw_tables = page.extract_tables(table_settings)
                
                if not raw_tables:
                    st.write(f"No tables found on page {page_no}")
                    continue
                
                st.write(f"Found {len(raw_tables)} table(s) on page {page_no}")
                
                for table_idx, raw_table in enumerate(raw_tables, start=1):
                    st.write(f"\n**Table {table_idx} (Page {page_no})**")
                    
                    # Show raw extraction
                    st.write("Raw table data (first 5 rows):")
                    for i, row in enumerate(raw_table[:5]):
                        st.write(f"Row {i}: {row}")
                    
                    # Convert to DataFrame - keep everything as strings initially
                    if not raw_table or len(raw_table) == 0:
                        continue
                    
                    # Filter out completely empty rows
                    cleaned_rows = []
                    for row in raw_table:
                        if row and any(cell and str(cell).strip() for cell in row):
                            cleaned_rows.append([str(cell).strip() if cell else '' for cell in row])
                    
                    if len(cleaned_rows) < 2:
                        st.write("Table has less than 2 rows, skipping")
                        continue
                    
                    # Use first row as headers
                    headers = cleaned_rows[0]
                    data_rows = cleaned_rows[1:]
                    
                    # Create DataFrame
                    df = pd.DataFrame(data_rows, columns=headers)
                    
                    st.write(f"Extracted DataFrame shape: {df.shape}")
                    st.dataframe(df.head())
                    
                    # Detect table type
                    table_type = detect_table_type_simple(df)
                    st.write(f"Detected type: **{table_type}**")
                    
                    tables.append({
                        "page": page_no,
                        "type": table_type,
                        "df": df
                    })
    
    except Exception as e:
        st.error(f"PDF extraction error: {str(e)}")
        import traceback
        st.code(traceback.format_exc())
    
    finally:
        try:
            os.unlink(tmp_path)
        except:
            pass
    
    return tables


def detect_table_type_simple(df):
    """Simple table type detection."""
    if df is None or df.empty:
        return "Other"
    
    # Convert entire dataframe to lowercase string
    all_text = ' '.join(df.astype(str).values.flatten()).lower()
    
    pl_keywords = ['revenue', 'sales', 'profit', 'income', 'ebitda', 'ebit', 'cost of sales', 'gross profit']
    bs_keywords = ['assets', 'liabilities', 'equity', 'capital', 'retained earnings']
    
    pl_score = sum(1 for kw in pl_keywords if kw in all_text)
    bs_score = sum(1 for kw in bs_keywords if kw in all_text)
    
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
    client_name = st.text_input("Client Name", "Sample Client")
with col2:
    project_name = st.text_input("Project Name", "Financial Analysis 2025")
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
    if df is None or df.empty:
        return None
    
    cols = {str(c).lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand is None:
            continue
        key = str(cand).lower().strip()
        if key in cols:
            return cols[key]
    return None

def convert_to_numeric_safe(series):
    """Safely convert series to numeric, preserving text where appropriate."""
    def convert_val(val):
        if pd.isna(val):
            return np.nan
        
        val_str = str(val).strip()
        if not val_str:
            return np.nan
        
        # Try to clean and convert
        try:
            # Remove commas
            clean = val_str.replace(',', '')
            # Handle parentheses (negative numbers)
            if '(' in clean:
                clean = clean.replace('(', '-').replace(')', '')
            return float(clean)
        except:
            return np.nan
    
    return series.apply(convert_val)
 
def compute_pl_kpis_extended(pl_df):
    """Compute extended P&L KPIs with more metrics."""
    x_col = pl_df.columns[0]
    
    def to_num(col):
        if col is None:
            return None
        return convert_to_numeric_safe(pl_df[col])
    
    # Search for columns
    revenue_col = safe_col_search(pl_df, ["revenue", "total revenue", "turnover", "sales"])
    gross_profit_col = safe_col_search(pl_df, ["gross profit", "grossprofit", "gross"])
    operating_exp_col = safe_col_search(pl_df, ["operating expenses", "operating expense", "opex"])
    operating_profit_col = safe_col_search(pl_df, ["operating profit", "operatingprofit", "ebit"])
    net_profit_col = safe_col_search(pl_df, ["profit after taxation", "profit after tax", "net profit", "net income", "pat"])
    ebitda_col = safe_col_search(pl_df, ["ebitda"])
    interest_col = safe_col_search(pl_df, ["interest", "finance costs", "finance cost"])
    tax_col = safe_col_search(pl_df, ["tax", "taxation", "income tax"])
    
    # Convert to numeric
    revenue = to_num(revenue_col)
    gross_profit = to_num(gross_profit_col)
    operating_exp = to_num(operating_exp_col)
    operating_profit = to_num(operating_profit_col)
    net_profit = to_num(net_profit_col)
    ebitda = to_num(ebitda_col)
    interest = to_num(interest_col)
    tax = to_num(tax_col)
    
    # Calculate COGS if not present
    cogs = None
    if revenue is not None and gross_profit is not None:
        cogs = revenue - gross_profit
    
    # Estimate operating income
    operating_income = None
    if operating_profit is not None and operating_exp is not None:
        operating_income = operating_profit + operating_exp
    
    kpi_df = pd.DataFrame({x_col: pl_df[x_col]})
    
    # ====================
    # PROFITABILITY RATIOS
    # ====================
    
    # 1. Gross Profit Margin
    if gross_profit is not None and revenue is not None:
        kpi_df["Gross_Profit_Margin_%"] = (gross_profit / revenue) * 100
    else:
        kpi_df["Gross_Profit_Margin_%"] = np.nan
    
    # 2. Operating Profit Margin (EBIT Margin)
    if operating_profit is not None and revenue is not None:
        kpi_df["Operating_Profit_Margin_%"] = (operating_profit / revenue) * 100
    else:
        kpi_df["Operating_Profit_Margin_%"] = np.nan
    
    # 3. Net Profit Margin
    if net_profit is not None and revenue is not None:
        kpi_df["Net_Profit_Margin_%"] = (net_profit / revenue) * 100
    else:
        kpi_df["Net_Profit_Margin_%"] = np.nan
    
    # 4. EBITDA Margin
    if ebitda is not None and revenue is not None:
        kpi_df["EBITDA_Margin_%"] = (ebitda / revenue) * 100
    else:
        kpi_df["EBITDA_Margin_%"] = np.nan
    
    # ====================
    # EFFICIENCY RATIOS
    # ====================
    
    # 5. Cost-to-Income Ratio
    if operating_exp is not None and operating_income is not None:
        kpi_df["Cost_to_Income_%"] = (operating_exp / operating_income) * 100
    else:
        kpi_df["Cost_to_Income_%"] = np.nan
    
    # 6. Operating Expense Ratio
    if operating_exp is not None and revenue is not None:
        kpi_df["Operating_Expense_Ratio_%"] = (operating_exp / revenue) * 100
    else:
        kpi_df["Operating_Expense_Ratio_%"] = np.nan
    
    # ====================
    # GROWTH METRICS
    # ====================
    
    # 7. Revenue Growth Rate (YoY)
    if revenue is not None:
        kpi_df["Revenue_Growth_%"] = revenue.pct_change() * 100
    else:
        kpi_df["Revenue_Growth_%"] = np.nan
    
    # 8. Gross Profit Growth Rate
    if gross_profit is not None:
        kpi_df["Gross_Profit_Growth_%"] = gross_profit.pct_change() * 100
    else:
        kpi_df["Gross_Profit_Growth_%"] = np.nan
    
    # 9. Operating Profit Growth Rate
    if operating_profit is not None:
        kpi_df["Operating_Profit_Growth_%"] = operating_profit.pct_change() * 100
    else:
        kpi_df["Operating_Profit_Growth_%"] = np.nan
    
    # 10. Net Profit Growth Rate
    if net_profit is not None:
        kpi_df["Net_Profit_Growth_%"] = net_profit.pct_change() * 100
    else:
        kpi_df["Net_Profit_Growth_%"] = np.nan
    
    # ====================
    # OTHER METRICS
    # ====================
    
    # 11. Tax Rate
    if tax is not None and net_profit is not None:
        profit_before_tax = net_profit + tax
        kpi_df["Effective_Tax_Rate_%"] = (tax / profit_before_tax) * 100
    else:
        kpi_df["Effective_Tax_Rate_%"] = np.nan
    
    # 12. Interest Coverage Ratio
    if operating_profit is not None and interest is not None:
        kpi_df["Interest_Coverage_Ratio"] = operating_profit / interest
    else:
        kpi_df["Interest_Coverage_Ratio"] = np.nan
    
    return x_col, kpi_df
 
def compute_bs_kpis_extended(bs_df, pl_df):
    """Compute extended Balance Sheet KPIs."""
    x_col = bs_df.columns[0]
    
    # Balance Sheet items
    total_assets_col = safe_col_search(bs_df, ["total assets", "totalasset", "total assets"])
    total_equity_col = safe_col_search(bs_df, ["total equity", "total equity", "shareholders equity", "shareholders' equity"])
    total_liabilities_col = safe_col_search(bs_df, ["total liabilities", "total liabilities"])
    current_assets_col = safe_col_search(bs_df, ["current assets", "current assets"])
    current_liabilities_col = safe_col_search(bs_df, ["current liabilities", "current liabilities"])
    cash_col = safe_col_search(bs_df, ["cash", "cash and cash equivalents"])
    inventory_col = safe_col_search(bs_df, ["inventory", "inventories", "stock"])
    receivables_col = safe_col_search(bs_df, ["receivables", "accounts receivable", "trade receivables"])
    debt_col = safe_col_search(bs_df, ["debt", "borrowings", "loans"])
    
    # P&L items
    profit_after_tax_col = safe_col_search(pl_df, ["profit after taxation", "profit after tax", "net profit", "net income"])
    revenue_col = safe_col_search(pl_df, ["revenue", "total revenue", "sales"])
    cogs_col = safe_col_search(pl_df, ["cost of sales", "cost of goods sold", "cogs"])
    
    # Convert to numeric
    total_assets = convert_to_numeric_safe(bs_df[total_assets_col]) if total_assets_col else None
    total_equity = convert_to_numeric_safe(bs_df[total_equity_col]) if total_equity_col else None
    total_liabilities = convert_to_numeric_safe(bs_df[total_liabilities_col]) if total_liabilities_col else None
    current_assets = convert_to_numeric_safe(bs_df[current_assets_col]) if current_assets_col else None
    current_liabilities = convert_to_numeric_safe(bs_df[current_liabilities_col]) if current_liabilities_col else None
    cash = convert_to_numeric_safe(bs_df[cash_col]) if cash_col else None
    inventory = convert_to_numeric_safe(bs_df[inventory_col]) if inventory_col else None
    receivables = convert_to_numeric_safe(bs_df[receivables_col]) if receivables_col else None
    debt = convert_to_numeric_safe(bs_df[debt_col]) if debt_col else None
    
    net_profit = convert_to_numeric_safe(pl_df[profit_after_tax_col]) if profit_after_tax_col else None
    revenue = convert_to_numeric_safe(pl_df[revenue_col]) if revenue_col else None
    cogs = convert_to_numeric_safe(pl_df[cogs_col]) if cogs_col else None
    
    kpi_df = pd.DataFrame({x_col: bs_df[x_col]})
    
    # ====================
    # PROFITABILITY RATIOS
    # ====================
    
    # 1. ROA (Return on Assets)
    if net_profit is not None and total_assets is not None:
        kpi_df["ROA_%"] = (net_profit.values / total_assets.values) * 100
    else:
        kpi_df["ROA_%"] = np.nan
    
    # 2. ROE (Return on Equity)
    if net_profit is not None and total_equity is not None:
        kpi_df["ROE_%"] = (net_profit.values / total_equity.values) * 100
    else:
        kpi_df["ROE_%"] = np.nan
    
    # ====================
    # LIQUIDITY RATIOS
    # ====================
    
    # 3. Current Ratio
    if current_assets is not None and current_liabilities is not None:
        kpi_df["Current_Ratio"] = current_assets / current_liabilities
    else:
        kpi_df["Current_Ratio"] = np.nan
    
    # 4. Quick Ratio (Acid Test)
    if current_assets is not None and inventory is not None and current_liabilities is not None:
        kpi_df["Quick_Ratio"] = (current_assets - inventory) / current_liabilities
    else:
        kpi_df["Quick_Ratio"] = np.nan
    
    # 5. Cash Ratio
    if cash is not None and current_liabilities is not None:
        kpi_df["Cash_Ratio"] = cash / current_liabilities
    else:
        kpi_df["Cash_Ratio"] = np.nan
    
    # ====================
    # LEVERAGE RATIOS
    # ====================
    
    # 6. Debt-to-Equity Ratio
    if debt is not None and total_equity is not None:
        kpi_df["Debt_to_Equity"] = debt / total_equity
    else:
        kpi_df["Debt_to_Equity"] = np.nan
    
    # 7. Debt-to-Assets Ratio
    if debt is not None and total_assets is not None:
        kpi_df["Debt_to_Assets_%"] = (debt / total_assets) * 100
    else:
        kpi_df["Debt_to_Assets_%"] = np.nan
    
    # 8. Equity Ratio
    if total_equity is not None and total_assets is not None:
        kpi_df["Equity_Ratio_%"] = (total_equity / total_assets) * 100
    else:
        kpi_df["Equity_Ratio_%"] = np.nan
    
    # ====================
    # EFFICIENCY RATIOS
    # ====================
    
    # 9. Asset Turnover
    if revenue is not None and total_assets is not None:
        kpi_df["Asset_Turnover"] = revenue.values / total_assets.values
    else:
        kpi_df["Asset_Turnover"] = np.nan
    
    # 10. Inventory Turnover
    if cogs is not None and inventory is not None:
        kpi_df["Inventory_Turnover"] = cogs.values / inventory.values
    else:
        kpi_df["Inventory_Turnover"] = np.nan
    
    # 11. Days Inventory Outstanding
    if kpi_df["Inventory_Turnover"].notna().any():
        kpi_df["Days_Inventory_Outstanding"] = 365 / kpi_df["Inventory_Turnover"]
    else:
        kpi_df["Days_Inventory_Outstanding"] = np.nan
    
    # 12. Receivables Turnover
    if revenue is not None and receivables is not None:
        kpi_df["Receivables_Turnover"] = revenue.values / receivables.values
    else:
        kpi_df["Receivables_Turnover"] = np.nan
    
    # 13. Days Sales Outstanding
    if kpi_df["Receivables_Turnover"].notna().any():
        kpi_df["Days_Sales_Outstanding"] = 365 / kpi_df["Receivables_Turnover"]
    else:
        kpi_df["Days_Sales_Outstanding"] = np.nan
    
    return x_col, kpi_df
 
def plot_and_save_line(x, series, title, ylabel, filename):
    """Create line chart and save to file."""
    plt.figure(figsize=(10,4.5))
    for name, vals in series.items():
        # Filter out NaN values
        mask = ~pd.isna(vals)
        if mask.any():
            plt.plot(x[mask], vals[mask], marker='o', label=name)
    plt.title(title)
    plt.xlabel("Year")
    plt.ylabel(ylabel)
    plt.grid(axis='y', linestyle='--', alpha=0.5)
    plt.legend()
    plt.tight_layout()
    plt.savefig(filename, dpi=150, bbox_inches='tight')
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
 
    # Template path
    template_path = "Innolead Situational Analysis Report Template From Scratch.pptx"
    
    # Check if template exists
    if not os.path.exists(template_path):
        st.warning(f"Template not found at: {template_path} - Creating report without template")
        prs = Presentation()
        prs.slide_width = Inches(10)
        prs.slide_height = Inches(7.5)
    else:
        prs = Presentation(template_path)
    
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
                    if ("p&l" in low or "profit" in low or "loss" in low):
                        pl_sheet = s
                        break
            if not bs_sheet:
                for s in sheet_names:
                    low = s.lower()
                    if "balance" in low or "sheet" in low:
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
            st.info("🔍 Extracting tables from PDF...")
            st.info("This may take a moment. Watch the detailed extraction process below:")
            
            with st.spinner("Processing PDF..."):
                extracted = extract_tables_from_pdf_advanced(file_bytes)
 
            st.success(f"✅ Extraction complete! Found {len(extracted)} table(s) in the PDF.")
 
            # Show all extracted tables
            st.header("📊 All Extracted Tables")
            for i, item in enumerate(extracted, start=1):
                with st.expander(f"Table {i} — Page {item['page']}, Type: {item['type']}", expanded=True):
                    st.dataframe(item['df'], use_container_width=True)
                    st.write(f"Shape: {item['df'].shape[0]} rows × {item['df'].shape[1]} columns")
 
            # Try to detect P&L and Balance Sheet
            pl_candidate, bs_candidate = detect_pl_bs_from_tables(extracted)
 
            if pl_candidate is not None:
                pl_df = pl_candidate
                st.success("✅ Auto-detected P&L table")
            else:
                st.warning("⚠️ No P&L table auto-detected. You can manually select from extracted tables.")
 
            if bs_candidate is not None:
                bs_df = bs_candidate
                st.success("✅ Auto-detected Balance Sheet table")
            else:
                st.warning("⚠️ No Balance Sheet table auto-detected. You can manually select from extracted tables.")
 
        else:
            st.error("Unsupported financial file type. Upload .xlsx or .pdf only.")
 
    # If no financial data, show message
    if pl_df is None and bs_df is None:
        st.info("💡 No financial data loaded. Upload an Excel or PDF file to generate financial KPIs.")
    
    # Prepare PPT
    try:
        # fill cover placeholders
        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "has_text_frame") and shape.has_text_frame:
                    text = shape.text
                    if "[Insert Client Name]" in text:
                        shape.text = text.replace("[Insert Client Name]", client_name)
                    if "{insert Project Name" in text:
                        shape.text = text.replace("{insert Project Name - e.g. [Client Name] Strategic Plan 2025–2028}", project_name)
                    if "Version:" in text:
                        shape.text = f"Version: {version}"
    except:
        st.warning("Could not update template placeholders")
 
    # Table of Contents
    try:
        slide_layout = prs.slide_layouts[1]
        toc_slide = prs.slides.add_slide(slide_layout)
        toc_slide.shapes.title.text = "Table of Contents"
        toc_body = toc_slide.placeholders[1].text_frame
        toc_list = []
        if pl_df is not None:
            toc_list += ["P&L Trends", "P&L KPIs (Extended)"]
        if bs_df is not None:
            toc_list += ["Balance Sheet Trends", "Balance Sheet KPIs (Extended)"]
        if stakeholder_df is not None:
            toc_list += [f"Stakeholder: {c}" for c in stakeholder_df.select_dtypes(include=["object"]).columns.tolist()]
    
        for entry in toc_list:
            p = toc_body.add_paragraph()
            p.text = f"- {entry}"
            p.level = 0
            p.font.size = Pt(12)
    except:
        st.warning("Could not create TOC slide")
 
    # ---------------------------
    # Financial visuals & KPIs
    # ---------------------------
    if pl_df is not None:
        st.header("📊 P&L Analysis")
        year_col = pl_df.columns[0]
 
        # P&L Trends visualization
        candidates_pl = {
            "Revenue": ["Revenue", "revenue", "total revenue", "sales"],
            "Operating Profit": ["Operating Profit", "OperatingProfit", "Operating profit", "EBIT"],
            "Net Profit": ["Profit After Taxation", "Profit After Tax", "profit after tax", "net profit", "net income"]
        }
        plot_cols = {}
        for label, cands in candidates_pl.items():
            found = safe_col_search(pl_df, cands)
            if found:
                plot_cols[label] = convert_to_numeric_safe(pl_df[found])
 
        if plot_cols:
            st.subheader("P&L Trends (interactive)")
            pl_chart_df = pd.DataFrame({year_col: pl_df[year_col]})
            for k, v in plot_cols.items():
                pl_chart_df[k] = v
            pl_melt = pl_chart_df.melt(id_vars=year_col, var_name="Metric", value_name="Amount").dropna()
            
            if not pl_melt.empty:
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
    
                try:
                    slide = prs.slides.add_slide(prs.slide_layouts[5] if len(prs.slide_layouts) > 5 else prs.slide_layouts[0])
                    slide.shapes.title.text = "P&L Trends"
                    slide.shapes.add_picture(pl_chart_path, Inches(1), Inches(1.4), width=Inches(8))
                except:
                    st.warning("Could not add P&L trends slide")
 
        # Compute extended P&L KPIs
        st.subheader("🔢 Computing Extended P&L KPIs...")
        x_col, pl_kpis = compute_pl_kpis_extended(pl_df)
        
        st.write("**Available KPIs:**")
        st.dataframe(pl_kpis)
        
        # Show interactive charts
        pl_kpis_plot = pl_kpis.rename(columns={x_col: "Year"})
        melt = pl_kpis_plot.melt(id_vars="Year", var_name="KPI", value_name="Value").dropna(subset=["Value"])
        
        if not melt.empty:
            st.subheader("P&L KPI Trends (interactive)")
            kpi_chart = alt.Chart(melt).mark_line(point=True).encode(
                x=alt.X("Year:O"),
                y=alt.Y("Value:Q"),
                color="KPI:N",
                tooltip=["Year", "KPI", "Value"]
            ).interactive().properties(height=400)
            st.altair_chart(kpi_chart, use_container_width=True)
 
        # Create multi-panel KPI visualization for PPT
        ensure_outputs()
        kpi_metrics = [col for col in pl_kpis.columns if col != x_col and pl_kpis[col].notna().any()]
        
        if kpi_metrics:
            # Create 3x4 grid for up to 12 KPIs
            n_metrics = min(len(kpi_metrics), 12)
            n_cols = 3
            n_rows = (n_metrics + n_cols - 1) // n_cols
            
            fig, axes = plt.subplots(n_rows, n_cols, figsize=(15, n_rows * 3))
            if n_rows == 1:
                axes = axes.reshape(1, -1)
            axes = axes.flatten()
            
            for idx, metric in enumerate(kpi_metrics[:12]):
                ax = axes[idx]
                data = pl_kpis[[x_col, metric]].dropna()
                if len(data) > 0:
                    ax.plot(data[x_col], data[metric], marker='o', linewidth=2, markersize=6)
                    ax.set_title(metric.replace('_', ' '), fontsize=10, fontweight='bold')
                    ax.grid(axis='y', linestyle='--', alpha=0.4)
                    ax.tick_params(labelsize=8)
            
            # Hide unused subplots
            for idx in range(n_metrics, len(axes)):
                axes[idx].set_visible(False)
            
            plt.tight_layout()
            kpi_img = os.path.join("outputs", "pl_kpis_extended.png")
            fig.savefig(kpi_img, dpi=150, bbox_inches='tight')
            plt.close(fig)
            
            try:
                slide = prs.slides.add_slide(prs.slide_layouts[5] if len(prs.slide_layouts) > 5 else prs.slide_layouts[0])
                slide.shapes.title.text = "P&L KPIs - Extended Analysis"
                slide.shapes.add_picture(kpi_img, Inches(0.5), Inches(1.2), width=Inches(9))
            except:
                st.warning("Could not add extended P&L KPIs slide")
 
    # Balance Sheet Analysis
    if bs_df is not None:
        st.header("🏦 Balance Sheet Analysis")
        year_col_bs = bs_df.columns[0]
        
        # BS Trends
        bs_candidates = {
            "Total Assets": ["Total assets", "Total Assets", "total assets"],
            "Total Equity": ["Total Equity", "Total equity", "total equity", "Shareholders equity"],
            "Total Liabilities": ["Total Liabilities", "Total liabilities", "total liabilities"]
        }
        plot_cols_bs = {}
        for label, cands in bs_candidates.items():
            found = safe_col_search(bs_df, cands)
            if found:
                plot_cols_bs[label] = convert_to_numeric_safe(bs_df[found])
 
        if plot_cols_bs:
            st.subheader("Balance Sheet Trends (interactive)")
            bs_chart_df = pd.DataFrame({year_col_bs: bs_df[year_col_bs]})
            for k,v in plot_cols_bs.items():
                bs_chart_df[k] = v
            bs_melt = bs_chart_df.melt(id_vars=year_col_bs, var_name="Metric", value_name="Amount").dropna()
            
            if not bs_melt.empty:
                bs_chart = alt.Chart(bs_melt).mark_line(point=True).encode(
                    x=alt.X(f"{year_col_bs}:O"),
                    y="Amount:Q",
                    color="Metric:N",
                    tooltip=[year_col_bs, "Metric", "Amount"]
                ).interactive()
                st.altair_chart(bs_chart, use_container_width=True)
    
                bs_chart_path = os.path.join("outputs", "bs_trends.png")
                plot_and_save_line(bs_df[year_col_bs], plot_cols_bs, "Balance Sheet Trends", "Amount", bs_chart_path)
                
                try:
                    slide = prs.slides.add_slide(prs.slide_layouts[5] if len(prs.slide_layouts) > 5 else prs.slide_layouts[0])
                    slide.shapes.title.text = "Balance Sheet Trends"
                    slide.shapes.add_picture(bs_chart_path, Inches(1), Inches(1.4), width=Inches(8))
                except:
                    st.warning("Could not add BS trends slide")
 
        # Compute extended BS KPIs (requires pl_df)
        if pl_df is not None:
            st.subheader("🔢 Computing Extended Balance Sheet KPIs...")
            x_col_bs, bs_kpis = compute_bs_kpis_extended(bs_df, pl_df)
            
            st.write("**Available KPIs:**")
            st.dataframe(bs_kpis)
            
            # Interactive charts
            bs_kpis_plot = bs_kpis.rename(columns={x_col_bs: "Year"})
            bs_melt = bs_kpis_plot.melt(id_vars="Year", var_name="KPI", value_name="Value").dropna(subset=["Value"])
            
            if not bs_melt.empty:
                st.subheader("Balance Sheet KPI Trends (interactive)")
                bs_kpi_chart = alt.Chart(bs_melt).mark_line(point=True).encode(
                    x=alt.X("Year:O"),
                    y=alt.Y("Value:Q"),
                    color="KPI:N",
                    tooltip=["Year","KPI","Value"]
                ).interactive().properties(height=400)
                st.altair_chart(bs_kpi_chart, use_container_width=True)
 
            # Create multi-panel visualization
            bs_kpi_metrics = [col for col in bs_kpis.columns if col != x_col_bs and bs_kpis[col].notna().any()]
            
            if bs_kpi_metrics:
                n_metrics = min(len(bs_kpi_metrics), 12)
                n_cols = 3
                n_rows = (n_metrics + n_cols - 1) // n_cols
                
                fig, axes = plt.subplots(n_rows, n_cols, figsize=(15, n_rows * 3))
                if n_rows == 1:
                    axes = axes.reshape(1, -1)
                axes = axes.flatten()
                
                for idx, metric in enumerate(bs_kpi_metrics[:12]):
                    ax = axes[idx]
                    data = bs_kpis[[x_col_bs, metric]].dropna()
                    if len(data) > 0:
                        ax.plot(data[x_col_bs], data[metric], marker='o', linewidth=2, markersize=6, color='darkgreen')
                        ax.set_title(metric.replace('_', ' '), fontsize=10, fontweight='bold')
                        ax.grid(axis='y', linestyle='--', alpha=0.4)
                        ax.tick_params(labelsize=8)
                
                for idx in range(n_metrics, len(axes)):
                    axes[idx].set_visible(False)
                
                plt.tight_layout()
                bs_kpi_img = os.path.join("outputs", "bs_kpis_extended.png")
                fig.savefig(bs_kpi_img, dpi=150, bbox_inches='tight')
                plt.close(fig)
                
                try:
                    slide = prs.slides.add_slide(prs.slide_layouts[5] if len(prs.slide_layouts) > 5 else prs.slide_layouts[0])
                    slide.shapes.title.text = "Balance Sheet KPIs - Extended Analysis"
                    slide.shapes.add_picture(bs_kpi_img, Inches(0.5), Inches(1.2), width=Inches(9))
                except:
                    st.warning("Could not add extended BS KPIs slide")
        else:
            st.warning("P&L data required to compute some Balance Sheet KPIs (ROA, ROE, etc.)")
 
    # Stakeholder slides
    if stakeholder_df is not None:
        for col in stakeholder_df.select_dtypes(include=["object"]).columns:
            responses = stakeholder_df[col].dropna().astype(str).tolist()
            if responses:
                try:
                    add_text_slide_chunked(prs, f"{col}", responses, max_per_slide=10)
                except:
                    st.warning(f"Could not add stakeholder slide for {col}")
 
    # Save & Download
    ensure_outputs()
    filename = f"{client_name.replace(' ', '_')}_Financial_Report_Extended_v{version}.pptx"
    output_path = os.path.join("outputs", filename)
    
    try:
        prs.save(output_path)
        st.success(f"✅ Report saved to {output_path}")
        
        with open(output_path, "rb") as f:
            st.download_button(
                label="📥 Download Extended Report",
                data=f,
                file_name=os.path.basename(output_path),
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
            )
    except Exception as e:
        st.error(f"Error saving presentation: {str(e)}")