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
    
    # Strip spaces from column names
    inventory_df.columns = inventory_df.columns.str.strip()
    item_master_df.columns = item_master_df.columns.str.strip()
    
    # Detect Volume column in Item Master
    volume_columns = [col for col in item_master_df.columns if 'volume' in col.lower()]
    if not volume_columns:
        st.error("No Volume column found in Item Master file.")
    else:
        volume_col = volume_columns[0]  # take the first match

        # Merge Inventory with Item Master
        merged_df = pd.merge(
            inventory_df,
            item_master_df,
            left_on=['Client', 'Item'],
            right_on=['Client', 'Item No'],
            how='inner'
        )
        
        # Strip columns again after merge
        merged_df.columns = merged_df.columns.str.strip()
        
        # Check for Count Qty On Hand column
        if 'Count Qty On Hand' not in merged_df.columns:
            st.error("Column 'Count Qty On Hand' not found in Inventory file.")
        else:
            # Calculate Volume safely
            merged_df['Volume'] = merged_df['Count Qty On Hand'] * merged_df[volume_col]
            
            # Select relevant columns
            output_columns = ['Client', 'Item', 'Whse', 'Count Qty On Hand', 'Count Qty Available', 'Volume']
            # Keep only columns that exist
            output_columns = [col for col in output_columns if col in merged_df.columns]
            output_df = merged_df[output_columns]
            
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
