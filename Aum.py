import streamlit as st
import pandas as pd
import io
from datetime import datetime
import xlsxwriter

# ==================================================
# PAGE CONFIGURATION
# ==================================================
st.set_page_config(
    page_title="AUM Data Processor",
    page_icon="📊",
    layout="wide"
)

# ==================================================
# CUSTOM CSS
# ==================================================
st.markdown("""
    <style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 2rem;
    }
    .sub-header {
        font-size: 1.2rem;
        color: #555;
        text-align: center;
        margin-bottom: 2rem;
    }
    .upload-section {
        background-color: #f0f2f6;
        padding: 2rem;
        border-radius: 10px;
        margin-bottom: 2rem;
    }
    .success-box {
        background-color: #d4edda;
        border: 1px solid #c3e6cb;
        border-radius: 5px;
        padding: 1rem;
        margin: 1rem 0;
    }
    .info-box {
        background-color: #d1ecf1;
        border: 1px solid #bee5eb;
        border-radius: 5px;
        padding: 1rem;
        margin: 1rem 0;
    }
    .warning-box {
        background-color: #fff3cd;
        border: 1px solid #ffeaa7;
        border-radius: 5px;
        padding: 1rem;
        margin: 1rem 0;
    }
    </style>
""", unsafe_allow_html=True)

# ==================================================
# HEADER
# ==================================================
st.markdown('<div class="main-header">📊 AUM Data Processor</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">Upload your files and process AUM data with automated tagging and calculations</div>', unsafe_allow_html=True)

# ==================================================
# HELPER FUNCTIONS
# ==================================================

def find_col(df, possible):
    """Find column from list of possible names"""
    for c in possible:
        if c in df.columns:
            return c
    raise Exception(f"Missing required column: {possible}")

def process_aum_data(input_file, master_file):
    """Main processing function"""
    
    try:
        # ==================================================
        # READ INPUT FILE - PRESERVE ORIGINAL COLUMNS
        # ==================================================
        # First read to identify date columns
        df_temp = pd.read_excel(input_file, nrows=5)
        date_cols_original = []
        for col in df_temp.columns:
            if 'date' in str(col).lower():
                date_cols_original.append(col)

        # Read file and convert date columns to string to preserve format
        df_original = pd.read_excel(input_file, dtype={col: str for col in date_cols_original})

        # For columns that Excel read as datetime, format them back to DD/MM/YYYY
        for col in date_cols_original:
            if col in df_original.columns:
                try:
                    temp_dates = pd.to_datetime(df_original[col], errors='coerce')
                    mask = temp_dates.notna()
                    df_original.loc[mask, col] = temp_dates[mask].dt.strftime('%d/%m/%Y')
                except:
                    pass

        base_rows = len(df_original)

        # Store original data including dates BEFORE any processing
        original_data_backup = df_original.copy()

        # Create working copy with normalized columns for processing
        df = df_original.copy()
        original_columns = df.columns.tolist()

        # Create mapping of normalized -> original column names
        col_mapping = {}
        normalized_cols = []

        for orig_col in df.columns:
            norm_col = str(orig_col).strip().lower().replace(" ", "_")
            normalized_cols.append(norm_col)
            col_mapping[norm_col] = orig_col

        df.columns = normalized_cols

        # ==================================================
        # FIND REQUIRED COLUMNS
        # ==================================================
        rm_col      = find_col(df, ["rmname", "rnname"])
        holding_col = find_col(df, ["holdingdate"])
        group_col   = find_col(df, ["groupname"])
        mkt_col     = find_col(df, ["mktvalue"])
        accr_col    = find_col(df, ["aaccruedint"])

        # ==================================================
        # BASE TAG COLUMNS
        # ==================================================
        df["del_tag"] = ""
        df["ambit_first"] = ""
        df["custody"] = ""
        df["heldaway"] = ""
        df["advisory"] = ""

        # ==================================================
        # LOGIC FLAGS
        # ==================================================
        is_ambit = df["client_name"].str.contains("ambit wealth private limited", case=False, na=False)
        is_dummy = df["client_name"].str.contains("dummy", case=False, na=False)
        is_del_mf  = df["security_code"].str.contains("mfapplication", case=False, na=False)
        is_del_tds = df["security_code"].str.contains("tdsaccount", case=False, na=False)
        is_del_int = df["security_code"].str.contains("intaccpur", case=False, na=False)

        is_dv = df["client_name"].str.contains("dovetail|varanium", case=False, na=False)
        ws_pms = df["ws_account_code"].astype(str).str.startswith(("ND","DS","DM"), na=False)

        # ==================================================
        # AMBIT FIRST (FINAL – OVERRIDES DEL PMS)
        # ==================================================
        ambit_first_mask = (
            df["ws_account_code"].astype(str).str.startswith("ND", na=False) &
            df["schemename"].str.contains("ambit first", case=False, na=False)
        )

        df.loc[ambit_first_mask, "ambit_first"] = "Ambit First"

        # ==================================================
        # DEL TAG LOGIC
        # ==================================================
        df.loc[is_ambit, "del_tag"] = "Del AWPL"
        df.loc[(df["del_tag"]=="") & is_dummy, "del_tag"] = "Del Dummy"
        df.loc[(df["del_tag"]=="") & is_del_mf, "del_tag"] = "Del MF"
        df.loc[(df["del_tag"]=="") & is_del_tds, "del_tag"] = "Del TDS"
        df.loc[(df["del_tag"]=="") & is_del_int, "del_tag"] = "Del INT"

        # Del PMS only if NOT Ambit First
        df.loc[
            (df["del_tag"]=="") & ws_pms & ~is_dv & ~ambit_first_mask,
            "del_tag"
        ] = "Del PMS"

        # Length + Del PAN
        df["length"] = df["ws_account_code"].astype(str).str.len()
        df.loc[(df["del_tag"]=="") & (df["length"]==10), "del_tag"] = "Del PAN"

        # ==================================================
        # CUSTODY
        # ==================================================
        custody_ws = ["2902","2903","83364","125254","83950","125217"]
        df.loc[
            df["ws_account_code"].astype(str).isin(custody_ws) &
            df["security_code"].astype(str).str.startswith("EQ", na=False),
            "custody"
        ] = "Custody"

        # ==================================================
        # HELDAWAY (UPDATED LOGIC - REMOVED HA|HAN CONDITION)
        # ==================================================
        ambit_exclusion = (
            "ambit anchor|ambit build india|ambit alpha growth|ambit bespoke fi|"
            "ambit bespoke|ambit caliber|ambit caliber h|ambit iris|"
            "ambit liquid|ambit maximus smart factor|ambit multi-asset"
        )

        df.loc[
            (df["schemename"].str.strip().str.lower() == "held away") &
            ~df["security_name"].str.contains(ambit_exclusion, case=False, na=False),
            "heldaway"
        ] = "Held Away"

        # ==================================================
        # ADVISORY
        # ==================================================
        advisory_ws = ["124654","1235529","1235537","1235526","1235525","126873"]
        df.loc[
            df["ws_account_code"].astype(str).isin(advisory_ws),
            "advisory"
        ] = "Advisory"

        # ==================================================
        # SYSTEM / CALCULATED COLUMNS
        # ==================================================
        df["Banker Name system"] = df[rm_col]

        # UPDATE: Dovetail + Dummy RM logic
        dovetail_dummy_mask = (
            df["client_name"].str.contains("dovetail", case=False, na=False) &
            df[rm_col].str.contains("dummy", case=False, na=False)
        )
        df.loc[dovetail_dummy_mask, "Banker Name system"] = "Ambit GPC Service Pool"

        df["AUM"] = (
            pd.to_numeric(df[mkt_col], errors="coerce").fillna(0) +
            pd.to_numeric(df[accr_col], errors="coerce").fillna(0)
        )

        df["AUM In Cr."] = (
            pd.to_numeric(df[mkt_col], errors="coerce").fillna(0)
            +
            pd.to_numeric(df[accr_col], errors="coerce").fillna(0)
        ) / 1e7

        # Round to 6 decimals
        df["AUM In Cr."] = df["AUM In Cr."].round(6)

        df["Family name system"] = df[group_col]

        # Date handling
        holding_tmp = pd.to_datetime(df[holding_col], errors="coerce")
        df["Month"] = holding_tmp.dt.strftime("%b-%Y")
        df["Month 2"] = holding_tmp.dt.strftime("%b")

        for c in ["NTB Month","NTB FY","PMS Fee","Regular/Direct","Remark"]:
            df[c] = ""

        # ==================================================
        # READ MASTER FILES (DEDUPED)
        # ==================================================
        scheme   = pd.read_excel(master_file, sheet_name="Scheme Master", header=1)
        client   = pd.read_excel(master_file, sheet_name="Client Master")
        family   = pd.read_excel(master_file, sheet_name="Manual Family Mapping")
        employee = pd.read_excel(master_file, sheet_name="Employee Mapping Master")
        ntb_data = pd.read_excel(master_file, sheet_name="NTB Data")

        for m in [scheme, client, family, employee, ntb_data]:
            m.columns = m.columns.astype(str).str.strip().str.lower().str.replace(" ", "_")

        scheme   = scheme[["symbolid","dimname15_-_new","astclsname_new","manufacturer_name"]].drop_duplicates("symbolid")
        client   = client[["clientcode","pannumber","billgroup"]].drop_duplicates("clientcode")
        family   = family[["clientcode","groupname"]].drop_duplicates("clientcode")
        employee = employee[["banker_name","banker_name_new","banker_group_name","group_tag"]].drop_duplicates("banker_name")
        ntb_data = ntb_data[["family_name","month","fy"]].drop_duplicates("family_name")

        # ==================================================
        # MERGES (ROW SAFE – NO EXTRA ROWS)
        # ==================================================
        df = df.merge(scheme, how="left", left_on="security_code", right_on="symbolid").drop(columns=["symbolid"])
        df.rename(columns={
            "dimname15_-_new":"Product Name New",
            "astclsname_new":"Asset Class New",
            "manufacturer_name":"Manufacturer Name New"
        }, inplace=True)

        df = df.merge(client, how="left", left_on="ws_account_code", right_on="clientcode").drop(columns=["clientcode"])
        df.rename(columns={
            "pannumber":"Pan",
            "billgroup":"PMS Fee Temp"
        }, inplace=True)

        # ==================================================
        # PMS FEE BUCKETING LOGIC
        # ==================================================
        pms_fee_lower = df["PMS Fee Temp"].fillna("").astype(str).str.lower().str.strip()

        has_fixed = pms_fee_lower.str.contains("fixed", case=False, na=False)
        has_performance = pms_fee_lower.str.contains("performance", case=False, na=False)
        has_no_charge = pms_fee_lower.str.contains("no charge|no fee|nocharge|nofee", case=False, na=False)

        # Priority 1: Fixed & Performance Fee
        df.loc[has_fixed & has_performance, "PMS Fee"] = "Fixed & Performance Fee"
        # Priority 2: Fixed Fee only
        df.loc[has_fixed & ~has_performance, "PMS Fee"] = "Fixed Fee"
        # Priority 3: Performance Fee only
        df.loc[~has_fixed & has_performance, "PMS Fee"] = "Performance Fee"
        # Priority 4: No Fee
        df.loc[has_no_charge, "PMS Fee"] = "No Fee"

        df.drop(columns=["PMS Fee Temp"], inplace=True)

        family.rename(columns={"groupname":"Family Name New (Only for Broking)"}, inplace=True)
        df = df.merge(family, how="left", left_on="ws_account_code", right_on="clientcode").drop(columns=["clientcode"])

        # ==================================================
        # EMPLOYEE MAPPING - DOUBLE MATCH
        # ==================================================
        df = df.merge(
            employee, 
            how="left", 
            left_on="rmname", 
            right_on="banker_name",
            suffixes=("", "_emp1")
        ).drop(columns=["banker_name"], errors="ignore")

        df.rename(columns={
            "banker_name_new":"Banker Name New Match1",
            "banker_group_name":"Banker Group Name Match1",
            "group_tag":"Group Tag Match1"
        }, inplace=True)

        df = df.merge(
            employee,
            how="left",
            left_on="Banker Name system",
            right_on="banker_name",
            suffixes=("", "_emp2")
        ).drop(columns=["banker_name"], errors="ignore")

        df.rename(columns={
            "banker_name_new":"Banker Name New Match2",
            "banker_group_name":"Banker Group Name Match2",
            "group_tag":"Group Tag Match2"
        }, inplace=True)

        df["Banker Name New"] = df["Banker Name New Match1"].fillna(df["Banker Name New Match2"]).fillna("")
        df["Banker Group Name"] = df["Banker Group Name Match1"].fillna(df["Banker Group Name Match2"]).fillna("")
        df["Group Tag"] = df["Group Tag Match1"].fillna(df["Group Tag Match2"]).fillna("")

        df.drop(columns=[
            "Banker Name New Match1", "Banker Group Name Match1", "Group Tag Match1",
            "Banker Name New Match2", "Banker Group Name Match2", "Group Tag Match2"
        ], inplace=True)

        # ==================================================
        # NTB MONTH & NTB FY LOGIC (DOUBLE MATCHING)
        # ==================================================
        df = df.merge(
            ntb_data, 
            how="left", 
            left_on="groupname", 
            right_on="family_name",
            suffixes=("", "_ntb1")
        ).drop(columns=["family_name"], errors="ignore")

        df.rename(columns={
            "month":"NTB Month Match1",
            "fy":"NTB FY Match1"
        }, inplace=True)

        df = df.merge(
            ntb_data,
            how="left",
            left_on="Family Name New (Only for Broking)",
            right_on="family_name",
            suffixes=("", "_ntb2")
        ).drop(columns=["family_name"], errors="ignore")

        df.rename(columns={
            "month":"NTB Month Match2",
            "fy":"NTB FY Match2"
        }, inplace=True)

        df["NTB Month"] = df["NTB Month Match1"].fillna(df["NTB Month Match2"]).fillna("")
        df["NTB FY"] = df["NTB FY Match1"].fillna(df["NTB FY Match2"]).fillna("")

        df.drop(columns=["NTB Month Match1", "NTB FY Match1", "NTB Month Match2", "NTB FY Match2"], inplace=True)

        # ==================================================
        # REGULAR/DIRECT LOGIC
        # ==================================================
        has_direct = df["security_name"].str.contains("direct", case=False, na=False)
        has_etf_or_mf = df["Product Name New"].str.contains("ETF|Mutual Fund", case=False, na=False)

        df.loc[has_direct & has_etf_or_mf, "Regular/Direct"] = "Direct"
        df.loc[~(has_direct & has_etf_or_mf), "Regular/Direct"] = "Regular"

        # ==================================================
        # HELDAWAY REPLACEMENT LOGIC
        # ==================================================
        heldaway_mask = df["heldaway"] == "Held Away"

        df.loc[heldaway_mask, "Product Name New"] = "Held Away"
        df.loc[heldaway_mask, "Asset Class New"] = "Held Away"
        df.loc[heldaway_mask, "Manufacturer Name New"] = "Held Away"

        # ==================================================
        # RESTORE ORIGINAL COLUMN NAMES AND DATE FORMATS
        # ==================================================
        for i, orig_col in enumerate(original_columns):
            norm_col = normalized_cols[i]
            if norm_col in df.columns:
                df[norm_col] = original_data_backup.iloc[:, i]

        rename_dict = {}
        for norm_col in df.columns:
            if norm_col in col_mapping:
                rename_dict[norm_col] = col_mapping[norm_col]

        df.rename(columns=rename_dict, inplace=True)

        # ==================================================
        # FINAL COLUMN ORDER
        # ==================================================
        ordered_after_length = [
            "Banker Name system",
            "AUM",
            "AUM In Cr.",
            "Product Name New",
            "Asset Class New",
            "Manufacturer Name New",
            "Pan",
            "Family name system",
            "Family Name New (Only for Broking)",
            "NTB Month",
            "NTB FY",
            "PMS Fee",
            "Regular/Direct",
            "Banker Name New",
            "Banker Group Name",
            "Group Tag",
            "Month",
            "Month 2",
            "Remark"
        ]

        final_cols = []
        for c in df.columns:
            final_cols.append(c)
            if c == "length":
                final_cols.extend(ordered_after_length)

        final_cols = [c for c in dict.fromkeys(final_cols) if c in df.columns]
        df = df[final_cols]

        # ==================================================
        # FINAL SAFETY CHECK
        # ==================================================
        assert len(df) == base_rows, "❌ Row count mismatch detected!"

        # Filter for second sheet
        df_no_del_tag = df[df["del_tag"] == ""].copy()

        return df, df_no_del_tag, base_rows
        
    except Exception as e:
        raise Exception(f"Error processing data: {str(e)}")

def create_excel_output(df_all, df_no_del):
    """Create Excel file with two sheets"""
    output = io.BytesIO()
    
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        # Sheet 1: All data
        df_all.to_excel(writer, index=False, sheet_name='All Data')
        
        # Sheet 2: Only rows without Del Tag
        df_no_del.to_excel(writer, index=False, sheet_name='No Del Tag')
        
        # Get workbook
        workbook = writer.book
        
        # Format date columns in Sheet 1
        worksheet1 = writer.sheets['All Data']
        text_format = workbook.add_format({'num_format': '@'})
        
        for idx, col in enumerate(df_all.columns):
            if 'date' in str(col).lower():
                worksheet1.set_column(idx, idx, 15, text_format)
        
        # Format date columns in Sheet 2
        worksheet2 = writer.sheets['No Del Tag']
        
        for idx, col in enumerate(df_no_del.columns):
            if 'date' in str(col).lower():
                worksheet2.set_column(idx, idx, 15, text_format)
    
    output.seek(0)
    return output

# ==================================================
# MAIN APP
# ==================================================

# Initialize session state
if 'processed' not in st.session_state:
    st.session_state.processed = False
    st.session_state.df_all = None
    st.session_state.df_no_del = None
    st.session_state.base_rows = 0

# ==================================================
# FILE UPLOAD SECTION
# ==================================================
st.markdown('<div class="upload-section">', unsafe_allow_html=True)

col1, col2 = st.columns(2)

with col1:
    st.markdown("#### 📤 Upload INPUT AUM File")
    input_file = st.file_uploader(
        "Choose INPUT file (Excel)",
        type=['xlsx', 'xls'],
        key='input',
        help="Upload your AUM input data file"
    )

with col2:
    st.markdown("#### 📤 Upload MASTER Excel File")
    master_file = st.file_uploader(
        "Choose MASTER file (Excel)",
        type=['xlsx', 'xls'],
        key='master',
        help="Upload your master reference file with all lookup sheets"
    )

st.markdown('</div>', unsafe_allow_html=True)

# ==================================================
# PROCESS BUTTON
# ==================================================
if input_file and master_file:
    
    st.markdown("---")
    
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        if st.button("🚀 Process AUM Data", type="primary", use_container_width=True):
            
            with st.spinner("Processing your data... This may take a few moments."):
                
                try:
                    # Process the data
                    df_all, df_no_del, base_rows = process_aum_data(input_file, master_file)
                    
                    # Store in session state
                    st.session_state.processed = True
                    st.session_state.df_all = df_all
                    st.session_state.df_no_del = df_no_del
                    st.session_state.base_rows = base_rows
                    
                    st.success("✅ Data processed successfully!")
                    
                except Exception as e:
                    st.error(f"❌ Error: {str(e)}")
                    st.stop()

# ==================================================
# RESULTS SECTION
# ==================================================
if st.session_state.processed:
    
    st.markdown("---")
    st.markdown("## 📊 Processing Results")
    
    # Summary metrics
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        st.metric("Total Rows", f"{len(st.session_state.df_all):,}")
    
    with col2:
        st.metric("Rows without Del Tag", f"{len(st.session_state.df_no_del):,}")
    
    with col3:
        del_count = len(st.session_state.df_all) - len(st.session_state.df_no_del)
        st.metric("Rows with Del Tag", f"{del_count:,}")
    
    with col4:
        total_aum = st.session_state.df_all["AUM In Cr."].sum()
        st.metric("Total AUM (Cr.)", f"₹{total_aum:,.2f}")
    
    st.markdown("---")
    
    # Data preview tabs
    tab1, tab2 = st.tabs(["📋 All Data Preview", "📋 No Del Tag Preview"])
    
    with tab1:
        st.markdown("### All Data (First 100 rows)")
        st.dataframe(
            st.session_state.df_all.head(100),
            use_container_width=True,
            height=400
        )
    
    with tab2:
        st.markdown("### No Del Tag Data (First 100 rows)")
        st.dataframe(
            st.session_state.df_no_del.head(100),
            use_container_width=True,
            height=400
        )
    
    st.markdown("---")
    
    # Download section
    st.markdown("## 💾 Download Processed File")
    
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        
        # Generate Excel file
        excel_output = create_excel_output(st.session_state.df_all, st.session_state.df_no_del)
        
        # Download button
        st.download_button(
            label="⬇️ Download AUM_FINAL_OUTPUT.xlsx",
            data=excel_output,
            file_name=f"AUM_FINAL_OUTPUT_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )
        
        st.info("""
        📌 **Output file contains:**
        - **Sheet 1 (All Data)**: Complete processed dataset
        - **Sheet 2 (No Del Tag)**: Rows without deletion tags
        - Date columns preserved in DD/MM/YYYY format
        - All tagging and calculations applied
        """)

# ==================================================
# SIDEBAR - INFORMATION
# ==================================================
with st.sidebar:
    st.markdown("## ℹ️ About")
    st.markdown("""
    This application processes AUM (Assets Under Management) data with the following features:
    
    **✨ Key Features:**
    - Automated tagging (Del Tag, Custody, Advisory, etc.)
    - AUM calculations
    - Master file lookups
    - Date format preservation
    - PMS Fee bucketing
    - Banker mapping
    - NTB data integration
    
    **📋 Required Files:**
    1. **INPUT AUM File**: Your main AUM data
    2. **MASTER File**: Must contain these sheets:
       - Scheme Master
       - Client Master
       - Manual Family Mapping
       - Employee Mapping Master
       - NTB Data
    
    **📤 Output:**
    - Excel file with 2 sheets
    - All Data & No Del Tag views
    - Ready for analysis
    """)
    
    st.markdown("---")
    st.markdown("### 🔄 Processing Logic")
    st.markdown("""
    The app applies:
    - Del Tag rules
    - Ambit First identification
    - Custody flagging
    - Held Away logic
    - Advisory tagging
    - Banker name mapping
    - PMS fee bucketing
    - Regular/Direct classification
    """)
    
    st.markdown("---")
    st.markdown("**Version:** 1.0")
    st.markdown("**Last Updated:** January 2026")

# ==================================================
# FOOTER
# ==================================================
st.markdown("---")
st.markdown(
    "<div style='text-align: center; color: #666;'>Built with Streamlit | AUM Data Processor</div>",
    unsafe_allow_html=True
)