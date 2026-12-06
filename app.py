import streamlit as st
import pandas as pd
from rapidfuzz import process, fuzz
import io

st.set_page_config(page_title="Petty Cash - SAP Matcher", layout="wide")

st.title("📊 Petty Cash - SAP Best Match Finder")
st.write("Find the closest matching SAP item for each Petty Cash line item and export the result as an Excel file.")

# File Uploaders
col1, col2 = st.columns(2)
with col1:
    petty_file = st.file_uploader("1. Upload Petty Cash Excel", type=["xlsx", "xls"])
with col2:
    sap_file = st.file_uploader("2. Upload SAP Approved List Excel", type=["xlsx", "xls"])

# Weightage Settings
st.sidebar.header("⚙️ Matching Settings")
desc_weight = st.sidebar.slider("Description Weight (%)", 0, 100, 70)
price_weight = 100 - desc_weight
st.sidebar.write(f"Price Weight: **{price_weight}%**")

if petty_file and sap_file:
    df_petty = pd.read_excel(petty_file)
    df_sap = pd.read_excel(sap_file)

    # Column names clean up (lowercase & strip spaces for matching)
    df_petty.columns = df_petty.columns.str.strip().str.lower()
    df_sap.columns = df_sap.columns.str.strip().str.lower()

    st.success("Both files loaded successfully!")

    if st.button("🔍 Find Best Match"):
        results = []

        # Prepare SAP list for fast searching
        sap_descriptions = df_sap['description'].astype(str).fillna("").tolist()

        for idx, row in df_petty.iterrows():
            p_desc = str(row.get('description', '')).strip()
            try:
                p_price = float(row.get('unit price', 0))
            except:
                p_price = 0.0

            # Get top 15 text matches from SAP first
            top_text_matches = process.extract(
                p_desc,
                sap_descriptions,
                scorer=fuzz.token_sort_ratio,
                limit=15
            )

            best_score = -1
            best_sap_row = None

            for match_desc, text_score, sap_idx in top_text_matches:
                sap_row = df_sap.iloc[sap_idx]
                try:
                    s_price = float(sap_row.get('price', 0))
                except:
                    s_price = 0.0

                # Calculate Price Similarity Score (0 to 100)
                if p_price == 0 and s_price == 0:
                    price_score = 100.0
                elif max(p_price, s_price) == 0:
                    price_score = 0.0
                else:
                    diff = abs(p_price - s_price)
                    price_score = max(0.0, (1 - (diff / max(p_price, s_price))) * 100)

                # Combined Total Score
                total_score = (text_score * (desc_weight / 100.0)) + (price_score * (price_weight / 100.0))

                if total_score > best_score:
                    best_score = total_score
                    best_sap_row = sap_row

            # Build result row (1-to-1 match)
            results.append({
                "Petty Cash Sl No": row.get('sl no', idx + 1),
                "Petty Cash Description": row.get('description', ''),
                "Petty Cash UMO": row.get('umo', ''),
                "Invoice Date": row.get('invoice date', ''),
                "Petty Cash Unit Price": p_price,
                "SAP Item Code": best_sap_row.get('item code', '') if best_sap_row is not None else '',
                "SAP Description": best_sap_row.get('description', '') if best_sap_row is not None else '',
                "SAP UMO": best_sap_row.get('umo', '') if best_sap_row is not None else '',
                "SAP Price": best_sap_row.get('price', '') if best_sap_row is not None else '',
                "Match Confidence (%)": round(best_score, 1)
            })

        result_df = pd.DataFrame(results)

        st.subheader(f"✅ Matched Results ({len(result_df)} rows)")
        st.dataframe(result_df, use_container_width=True)

        # Convert DataFrame to Excel for download
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            result_df.to_excel(writer, index=False, sheet_name='Matched_Results')
        excel_data = output.getvalue()

        st.download_button(
            label="📥 Download Excel File (.xlsx)",
            data=excel_data,
            file_name="Petty_Cash_SAP_Matched.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
