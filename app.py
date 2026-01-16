import streamlit as st
import pandas as pd
import io

# Page configuration
st.set_page_config(
    page_title="Excel Attachments Processor",
    page_icon="📊",
    layout="centered"
)

# Title and description
st.title("📊 Excel Attachments Processor")
st.markdown("""
This tool processes Excel files by:
- **Separating attachments** into individual rows
- **Cleaning Item_Name** by removing `?` and replacing `.` and `/` with `,`
""")

st.divider()

# File uploader
uploaded_file = st.file_uploader(
    "Upload your Excel file",
    type=['xlsx', 'xls'],
    help="Upload an Excel file with an 'Attachments' column"
)

if uploaded_file is not None:
    try:
        # Load the file
        df = pd.read_excel(uploaded_file)
        
        # Display original data preview
        st.subheader("📋 Original Data Preview")
        st.dataframe(df.head(10), width='stretch')
        st.info(f"Total rows: {len(df)}")
        
        # Check if Attachments column exists
        if "Attachments" not in df.columns:
            st.error("❌ Column 'Attachments' not found in the Excel file!")
            st.write("Available columns:", list(df.columns))
        else:
            # Process button
            if st.button("🚀 Process File", type="primary", width='stretch'):
                with st.spinner("Processing..."):
                    # List to store expanded rows
                    expanded_rows = []
                    
                    for _, row in df.iterrows():
                        attachments = str(row["Attachments"])
                        
                        # If empty or NaN, keep row as-is
                        if attachments.strip().lower() in ["nan", "none", ""]:
                            expanded_rows.append(row)
                            continue
                        
                        # Split by comma
                        images = [img.strip() for img in attachments.split(",") if img.strip()]
                        
                        # Create a new row for each image
                        for img in images:
                            new_row = row.copy()
                            new_row["Attachments"] = img
                            expanded_rows.append(new_row)
                    
                    # Create new dataframe
                    new_df = pd.DataFrame(expanded_rows)
                    
                    # Clean Item_Name column: remove ? and replace . and / with ,
                    if "Item_Name" in new_df.columns:
                        new_df["Item_Name"] = new_df["Item_Name"].astype(str).str.replace("?", "", regex=False)
                        new_df["Item_Name"] = new_df["Item_Name"].str.replace(".", ",", regex=False)
                        new_df["Item_Name"] = new_df["Item_Name"].str.replace("/", ",", regex=False)
                    
                    # Display processed data preview
                    st.success("✅ Processing complete!")
                    st.subheader("📊 Processed Data Preview")
                    st.dataframe(new_df.head(10), width='stretch')
                    st.info(f"Total rows after processing: {len(new_df)}")
                    
                    # Create download button
                    output = io.BytesIO()
                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        new_df.to_excel(writer, index=False)
                    output.seek(0)
                    
                    st.download_button(
                        label="⬇️ Download Processed File",
                        data=output,
                        file_name="export_separated.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width='stretch'
                    )
    
    except Exception as e:
        st.error(f"❌ An error occurred: {str(e)}")
        st.exception(e)

else:
    st.info("👆 Please upload an Excel file to get started")

# Footer
st.divider()
st.markdown("""
<div style='text-align: center; color: #666; font-size: 0.9em;'>
    Made with ❤️ using Streamlit
</div>
""", unsafe_allow_html=True)
