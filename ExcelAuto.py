import streamlit as st
import pandas as pd

st.title("Excel Mapping Tool (A1 + A2 → A3)")

# Upload Excel files
a1_file = st.file_uploader("Upload a1.xlsx", type=["xlsx"])
a2_file = st.file_uploader("Upload a2.xlsx", type=["xlsx"])

if st.button("Process Files"):
    if a1_file is None or a2_file is None:
        st.error("Please upload both a1.xlsx and a2.xlsx")
    else:
        # Read both Excel files
        a1 = pd.read_excel(a1_file)
        a2 = pd.read_excel(a2_file)

        # Convert column A to string and clean
        a1['A'] = a1['A'].astype(str).str.strip()
        a2['A'] = a2['A'].astype(str).str.strip()

        # Create a mapping from A → B in a2
        mapping = dict(zip(a2['A'], a2['B']))

        # Update B column: if no match, put "NO"
        a1['B'] = a1['A'].map(mapping).fillna("NO")

        # Save to a downloadable Excel file
        output_file = "a3.xlsx"
        a1.to_excel(output_file, index=False)

        # Provide download button
        with open(output_file, "rb") as f:
            st.success("File processed successfully!")
            st.download_button(
                label="Download a3.xlsx",
                data=f,
                file_name="a3.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
