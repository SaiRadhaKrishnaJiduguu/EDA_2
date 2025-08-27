import pandas as pd

def merge_excel_files(file1, file2, output_file="merged_dataset.xlsx", merge_key="Primary Key"):
    """
    Merges two Excel files on a given key and saves the result.

    Parameters:
    -----------
    file1 : str
        Path to the first Excel file (e.g., orders/parts data).
    file2 : str
        Path to the second Excel file (e.g., repair/complaints data).
    output_file : str, optional
        Name of the output Excel file (default is 'merged_dataset.xlsx').
    merge_key : str, optional
        Column name on which to perform the merge (default is 'Primary Key').

    Returns:
    --------
    pd.DataFrame
        The merged DataFrame.
    """
    try:
        # Read both Excel files
        df1 = pd.read_excel(file1)
        df2 = pd.read_excel(file2)

        print("First dataset shape:", df1.shape)
        print("First dataset columns:", df1.columns.tolist())
        print("\nSecond dataset shape:", df2.shape)
        print("Second dataset columns:", df2.columns.tolist())

        # Perform left merge
        merged_df = df1.merge(df2,
                              on=merge_key,
                              how='left',
                              suffixes=('_orders', '_repairs'))

        # Save merged file
        merged_df.to_excel(output_file, index=False)
        print(f"\nMerged dataset saved successfully as '{output_file}'")

        # Display merge statistics
        print("\nMerge statistics:")
        print(f"Total records: {len(merged_df)}")
        print(f"Number of columns: {len(merged_df.columns)}")

        # Check for null values
        null_counts = merged_df.isnull().sum()
        if null_counts.any():
            print("\nColumns with null values:")
            print(null_counts[null_counts > 0])

        return merged_df

    except FileNotFoundError:
        print("Error: One or both Excel files not found. Please check file paths.")
    except Exception as e:
        print(f"An error occurred: {str(e)}")

try:
    merged = merge_excel_files(
        file1="Data_cleaning/cleaned_repair_data.xlsx",
        file2="Data_cleaning/cleaned_workorderdata.xlsx",
        output_file="Data_cleaning/merged_dataset.xlsx"  # optional
    )


    print("\nPreview of merged dataset:")
    print(merged.head())
except Exception as e:
    print(f"An error occurred: {str(e)}")

