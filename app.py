import streamlit as st
import pandas as pd
import io

st.title("Inventory Volume Calculator")

st.write("Upload your Inventory Report and Item Master Report Excel files.")

# Upload files
inventory_file = st.file_uploader("Upload Inventory Report", type=['xlsx', 'csv'])
item_master_file = st.file_uploader("Upload Item Master Report", type=['xlsx', 'csv'])

if inventory_file and item_master_file:
    # Load Inventory Report
    if inventory_file.name.endswith('.csv'):
        inventory_df = pd.read_csv(inventory_file)
    else:
        inventory_df = pd.read_excel(inventory_file)
        
    # Load Item Master Report
    if item_master_file.name.endswith('.csv'):
        item_master_df = pd.read_csv(item_master_file)
    else:
        item_master_df = pd.read_excel(item_master_file)
    
    # Clean column names
    inventory_df.columns = inventory_df.columns.str.strip()
    item_master_df.columns = item_master_df.columns.str.strip()
    
    # Merge Inventory with Item Master on Client and Item / Item No
    merged_df = pd.merge(
        inventory_df,
        item_master_df,
        left_on=['Client', 'Item'],
        right_on=['Client', 'Item No'],
        how='inner'
    )
    
    # Calculate Volume
    merged_df['Volume'] = merged_df['Count Qty On Hand'] * merged_df['Volume']
    
    # Select relevant columns for output
    output_columns = ['Client', 'Item', 'Whse', 'Count Qty On Hand', 'Count Qty Available', 'Volume']
    output_df = merged_df[output_columns]
    
    # Preview
    st.write("Preview of output:")
    st.dataframe(output_df.head(20))
    
    # Create Excel in memory
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        output_df.to_excel(writer, index=False)
    processed_data = output.getvalue()
    
    # Download button
    st.download_button(
        label="Download Excel",
        data=processed_data,
        file_name="inventory_with_volume.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
