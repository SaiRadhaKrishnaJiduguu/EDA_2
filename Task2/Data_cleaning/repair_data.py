import pandas as pd
import numpy as np


def load_repair_data():
    # Create column names based on the structure observed in the data
    columns = [
        'Primary_Key', 'Order_No', 'Segment_Number', 'Coverage', 'Qty',
        'Part_Manufacturer', 'Part_Number', 'Part_Description', 'Revenue',
        'Cost', 'Invoice_Date', 'Actual_Hours', 'Segment_Total'
    ]

    # Load the Excel data and convert all columns to string type initially
    df = pd.read_excel('Data for Task 2.xlsx', names=columns, engine='openpyxl', dtype=str)
    return df


def clean_repair_data(df):
    # a. Handle missing values
    df = df.replace('', np.nan)

    # Clean numeric columns
    numeric_columns = ['Qty', 'Revenue', 'Cost', 'Actual_Hours', 'Segment_Total']
    for col in numeric_columns:
        # Convert to string first to handle any potential formatting
        df[col] = df[col].astype(str)
        # Remove currency symbols and commas
        df[col] = df[col].str.replace('$', '').str.replace(',', '')
        # Convert to numeric
        df[col] = pd.to_numeric(df[col], errors='coerce')
        # Fill NaN values with 0
        df[col] = df[col].fillna(0)

    # Fill categorical columns
    df['Coverage'] = df['Coverage'].fillna('No Coverage')
    df['Part_Description'] = df['Part_Description'].fillna('No Description')
    df['Part_Manufacturer'] = df['Part_Manufacturer'].fillna('Unknown')

    # Remove duplicates
    df = df.drop_duplicates()

    # Format correction
    # Convert dates - first ensure it's string
    df['Invoice_Date'] = df['Invoice_Date'].astype(str)
    df['Invoice_Date'] = pd.to_datetime(df['Invoice_Date'], format='%Y%m%d', errors='coerce')

    # Clean text columns
    text_columns = ['Primary_Key', 'Order_No', 'Part_Number', 'Part_Description', 'Part_Manufacturer']
    for col in text_columns:
        df[col] = df[col].astype(str).str.strip()

    return df


def analyze_data(df):
    print("\nDataset Overview:")
    print("-----------------")
    print(f"Total Records: {len(df)}")
    print(f"Unique Orders: {df['Order_No'].nunique()}")
    print("\nMissing Values Summary:")
    print(df.isnull().sum())
    print("\nData Types:")
    print(df.dtypes)

    # Additional analysis
    print("\nNumeric Columns Summary:")
    numeric_columns = ['Qty', 'Revenue', 'Cost', 'Actual_Hours', 'Segment_Total']
    print(df[numeric_columns].describe())

    return df


def clean_coverage_data(df):
    """
    Clean and categorize the Coverage column while handling missing data
    """
    # First, let's handle completely missing or empty values
    df['Coverage'] = df['Coverage'].fillna('No Coverage Specified')

    # Function to extract and standardize information
    def extract_coverage_info(text):
        if pd.isna(text) or str(text).strip() == '':
            return {
                'coverage_type': 'No Coverage',
                'contact': None,
                'phone': None,
                'service_type': None,
                'details': None
            }

        text = str(text).strip()
        info = {
            'coverage_type': 'Other',
            'contact': None,
            'phone': None,
            'service_type': None,
            'details': None
        }

        # Extract phone numbers
        import re
        phone_pattern = r'\d{3}-\d{3}-\d{4}'
        phones = re.findall(phone_pattern, text)
        if phones:
            info['phone'] = phones[0]

        # Identify contact persons
        if 'MIKE' in text.upper():
            info['contact'] = 'Mike'
            info['coverage_type'] = 'Employee Coverage'
        elif 'MARK' in text.upper():
            info['contact'] = 'Mark'
            info['coverage_type'] = 'Employee Coverage'

        # Identify service types
        if 'PUT 50 GAL' in text.upper():
            info['service_type'] = 'Fuel Service'
            info['details'] = '50 GAL'
        elif 'PDI' in text.upper():
            info['service_type'] = 'PDI Service'
        elif 'SERVICE CALL' in text.upper():
            info['service_type'] = 'Service Call'
            # Extract miles if present
            miles = re.findall(r'(\d+)\s*MILES', text)
            if miles:
                info['details'] = f"{miles[0]} miles"
        elif 'CLAIM' in text.upper() or 'WARRANTY' in text.upper():
            info['service_type'] = 'Warranty Claim'
            # Extract claim numbers
            claims = re.findall(r'CLAIM#?\s*(\d+)', text)
            if claims:
                info['details'] = f"Claim #{claims[0]}"
        elif 'INSPECTION' in text.upper():
            info['service_type'] = 'Inspection'

        return info

    # # Apply the extraction to create new columns
    # coverage_info = df['Coverage'].apply(extract_coverage_info)

    # Create new columns from the extracted information
    # df['Coverage_Type'] = coverage_info.apply(lambda x: x['coverage_type'])
    # df['Contact_Person'] = coverage_info.apply(lambda x: x['contact'])
    # df['Contact_Phone'] = coverage_info.apply(lambda x: x['phone'])
    # df['Service_Type'] = coverage_info.apply(lambda x: x['service_type'])
    # df['Service_Details'] = coverage_info.apply(lambda x: x['details'])
    #
    # # Create summary flags
    # df['Has_Contact'] = df['Contact_Person'].notna()
    # df['Has_Phone'] = df['Contact_Phone'].notna()
    # df['Has_Service'] = df['Service_Type'].notna()

    return df


def handle_quantity_data(df):
    """
    Handle negative values and missing data in the Quantity column
    """
    # Create a copy of original quantity for reference
    df['Original_Qty'] = df['Qty']

    # Convert Qty to numeric, coercing errors to NaN
    df['Qty'] = pd.to_numeric(df['Qty'], errors='coerce')

    # Handle missing values
    missing_qty = df['Qty'].isna()
    df.loc[missing_qty, 'Qty'] = 0
    df['Has_Missing_Qty'] = missing_qty

    # Handle negative values
    negative_qty = df['Qty'] < 0
    df['Has_Negative_Qty'] = negative_qty

    # Create quantity statistics columns
    df['Qty_Absolute'] = df['Qty'].abs()  # Absolute value
    df['Qty_Type'] = pd.cut(df['Qty'],
                            bins=[-float('inf'), -1, 0, 1, 10, float('inf')],
                            labels=['Negative', 'Zero', 'Single', 'Small Batch', 'Large Batch'])

    return df





def main():
    try:
        # Load your data
        print("Loading data...")
        df = pd.read_excel('Data for Task 2.xlsx')

        # Clean and categorize coverage data
        print("Cleaning coverage data...")
        df_cleaned = clean_coverage_data(df)

        # # Handle quantity data
        # print("Processing quantity data...")
        # df_cleaned = handle_quantity_data(df)

        # Save the processed data
        output_file = 'cleaned_repair_data.xlsx'
        df_cleaned.to_excel(output_file, index=False)
        print(f"\nProcessed data saved to {output_file}")

        return df_cleaned

    except Exception as e:
        print(f"An error occurred: {str(e)}")
        return None


if __name__ == "__main__":
    df_final = main()