def export_excel_diff(file1_path, file2_path, output_path="differences.xlsx"):
    # 1. Load the Excel files
    df1 = pd.read_excel(file1_path)
    df2 = pd.read_excel(file2_path)

    # 2. Use the first column as the unique key (index)
    key_col = df1.columns[0]
    df1.set_index(key_col, inplace=True)
    df2.set_index(key_col, inplace=True)

    # 3. Compare with custom result names
    # result_names=("changes", "backup") replaces the default ("self", "other")
    try:
        diff = df1.compare(
            df2, 
            align_axis=1, 
            result_names=("changes", "backup"), 
            keep_equal=False
        )
        
        # 4. Export the result to Excel
        if not diff.empty:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                diff.to_excel(writer, sheet_name="Comparison")
            print(f"Comparison complete! Differences saved to {output_path}")
        else:
            print("No differences found between the two files.")
            
    except ValueError as e:
        print(f"Error: Ensure both files have the same columns and row keys. Details: {e}")

# Execution
export_excel_diff('BSBXCS303_Medivault_Client_MASTER.xlsx', 'BSBXCS303_Medivault_Client_MASTER_BACKUP-08122025.xlsx')