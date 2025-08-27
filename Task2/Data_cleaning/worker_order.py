import re
import pandas as pd
import numpy as np
from datetime import datetime
import logging
from deep_translator import GoogleTranslator


class DataCleaner:
    def __init__(self, file_path):
        """Initialize DataCleaner with file path."""
        self.file_path = file_path
        self.df = None
        self.setup_logging()

    def setup_logging(self):
        """Set up logging configuration."""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s'
        )
        self.logger = logging.getLogger(__name__)

    def load_data(self):
        """Load data from Excel file."""
        try:
            self.df = pd.read_excel(self.file_path)
            self.logger.info(f"Successfully loaded data with {len(self.df)} rows")
            return True
        except Exception as e:
            self.logger.error(f"Error loading data: {str(e)}")
            return False

    def inspect_data(self):
        """Inspect the column structure and data types."""
        self.logger.info("\nDataset Information:")
        self.logger.info(f"\nColumns: {self.df.columns.tolist()}")
        self.logger.info("\nData Types:")
        self.logger.info(self.df.dtypes)
        self.logger.info("\nMissing Values:")
        self.logger.info(self.df.isnull().sum())

    def clean_model_year(self):
        """Clean Model Year column."""
        try:
            # Replace 0 with NaN
            self.df['Model Year'] = self.df['Model Year'].replace(0, np.nan)

            # Valid year range check (assuming reasonable range)
            mask = (self.df['Model Year'].between(1990, datetime.now().year + 1))
            self.df.loc[~mask, 'Model Year'] = np.nan

            # Fill missing values with median
            # median_year = self.df['Model Year'].median()
            # self.df['Model Year'] = self.df['Model Year'].fillna(median_year)

            # Step 4: Fill missing values with mode (most common year)
            mode_year = self.df['Model Year'].mode().iloc[0]
            self.df['Model Year'] = self.df['Model Year'].fillna(mode_year)

            # Convert to integer
            self.df['Model Year'] = self.df['Model Year'].astype(int)

            self.logger.info("Model Year cleaning completed")
        except Exception as e:
            self.logger.error(f"Error cleaning Model Year: {str(e)}")

    def clean_serial_number(self):
        """
        Clean Serial Number column with standardized formatting.

        Cleaning steps:
        1. Convert to uppercase
        2. Handle NA# variations
        3. Remove special characters
        4. Standardize formatting
        5. Track modifications

        Returns:
            bool: True if cleaning successful, False otherwise
        """
        try:
            # Store original values for comparison
            self.df['Original_Serial'] = self.df['Serial Number'].copy()

            def standardize_serial(value):
                """Helper function to standardize individual serial numbers"""
                if pd.isna(value):
                    return 'NA#'

                # Convert to string and strip whitespace
                value = str(value).strip()

                # Handle various NA variations
                if value.upper() in ['NA#', 'NA', 'N/A', '#NA', 'NULL', '']:
                    return 'NA#'

                # Convert to uppercase and remove special characters
                clean_value = ''.join(char for char in value.upper() if char.isalnum() or char == '-')

                # Handle lowercase 'b' prefix specifically
                if value.startswith('b'):
                    clean_value = 'B' + clean_value[1:]

                return clean_value

            # Apply cleaning
            self.df['Serial Number'] = self.df['Serial Number'].apply(standardize_serial)

            # Add quality flag for modified values
            self.df['Serial_Number_Modified'] = (
                    self.df['Original_Serial'] != self.df['Serial Number']
            )

            # Generate summary statistics
            cleaning_summary = {
                'total_records': len(self.df),
                'modified_count': self.df['Serial_Number_Modified'].sum(),
                'na_count': (self.df['Serial Number'] == 'NA#').sum(),
                'unique_before': self.df['Original_Serial'].nunique(),
                'unique_after': self.df['Serial Number'].nunique()
            }

            # Log results
            self.logger.info("Serial Number Cleaning Summary:")
            for key, value in cleaning_summary.items():
                self.logger.info(f"{key}: {value}")


            return True

        except Exception as e:
            self.logger.error(f"Error in serial number cleaning: {str(e)}")
            return False

    def clean_meter_reading(self):
        """Clean Meter 1 Reading column."""
        try:
            # Convert to float and handle errors
            self.df['Meter 1 Reading'] = pd.to_numeric(self.df['Meter 1 Reading'], errors='coerce')

            # Replace 0 with NaN
            self.df['Meter 1 Reading'] = self.df['Meter 1 Reading'].replace(0, np.nan)

            # Remove negative values
            self.df.loc[self.df['Meter 1 Reading'] < 0, 'Meter 1 Reading'] = np.nan

            # Fill missing values with median
            median_reading = self.df['Meter 1 Reading'].median()
            self.df['Meter 1 Reading'] = self.df['Meter 1 Reading'].fillna(median_reading)

            # Round to 2 decimal places
            self.df['Meter 1 Reading'] = self.df['Meter 1 Reading'].round(2)

            self.logger.info("Meter Reading cleaning completed")
        except Exception as e:
            self.logger.error(f"Error cleaning Meter Reading: {str(e)}")

    def clean_cause_column(self):
        """
        Clean Cause column by handling missing values, standardizing format, and removing duplicates.
        """
        try:
            # Store original data for comparison
            self.df['Original_Cause'] = self.df['Cause'].copy()

            # Create result columns if they don't exist
            if 'Cause_Category' not in self.df.columns:
                self.df['Cause_Category'] = None
            if 'Part_Number' not in self.df.columns:
                self.df['Part_Number'] = None
            if 'Unit_Hours' not in self.df.columns:
                self.df['Unit_Hours'] = None

            def standardize_cause(text):
                """Standardize individual cause text"""
                # Handle missing values
                if pd.isna(text) or str(text).strip() == '':
                    return {
                        'cleaned_text': 'NO CAUSE SPECIFIED',
                        'category': 'UNKNOWN',
                        'part_number': None,
                        'hours': None
                    }

                # Convert to string and standardize
                text = str(text).strip().upper()

                # Extract part number
                part_number = None
                pn_match = re.search(r'PN:?\s*([A-Z0-9]+)', text)
                if pn_match:
                    part_number = pn_match.group(1)

                # Extract hours
                hours = None
                hrs_match = re.search(r'(?:HRS|HOURS):\s*(\d+\.?\d*)', text)
                if hrs_match:
                    try:
                        hours = float(hrs_match.group(1))
                    except ValueError:
                        hours = None

                # Determine category
                category = 'OTHER'
                categories = {
                    'FACTORY': ['FACTORY', 'NOT INSTALLED', 'NOT INCLUDED'],
                    'MATERIAL': ['POOR MATERIAL', 'FAULTY', 'BAD', 'POOR QUALITY'],
                    'MECHANICAL': ['BEARING', 'WORN', 'LOOSE', 'BROKEN'],
                    'ELECTRICAL': ['HARNESS', 'SENSOR', 'ECU', 'ECM', 'WIRE'],
                    'LEAKAGE': ['LEAK', 'LEAKING', 'SEAL', 'O-RING', 'ORING'],
                    'SOFTWARE': ['SOFTWARE', 'CALIBRATION', 'FAULT CODE']
                }

                for cat, keywords in categories.items():
                    if any(keyword in text for keyword in keywords):
                        category = cat
                        break

                return {
                    'cleaned_text': text,
                    'category': category,
                    'part_number': part_number,
                    'hours': hours
                }

            # Process each row
            for idx, row in self.df.iterrows():
                result = standardize_cause(row['Cause'])
                self.df.at[idx, 'Cause'] = result['cleaned_text']
                self.df.at[idx, 'Cause_Category'] = result['category']
                self.df.at[idx, 'Part_Number'] = result['part_number']
                self.df.at[idx, 'Unit_Hours'] = result['hours']

            # Remove duplicates
            initial_count = len(self.df)
            self.df = self.df.drop_duplicates(subset=['Cause'])
            duplicates_removed = initial_count - len(self.df)

            # Add modification flag
            self.df['Cause_Modified'] = (
                    self.df['Original_Cause'] != self.df['Cause']
            )

            # Generate cleaning report
            cleaning_stats = {
                'Total Records': len(self.df),
                'Missing Values Filled': (self.df['Cause'] == 'NO CAUSE SPECIFIED').sum(),
                'Duplicates Removed': duplicates_removed,
                'Parts Extracted': self.df['Part_Number'].notna().sum(),
                'Categories Found': self.df['Cause_Category'].value_counts().to_dict()
            }

            # Print cleaning report
            print("\nCause Column Cleaning Summary:")
            for key, value in cleaning_stats.items():
                if isinstance(value, dict):
                    print(f"\n{key}:")
                    for k, v in value.items():
                        print(f"  {k}: {v}")
                else:
                    print(f"{key}: {value}")

            return True

        except Exception as e:
            print(f"Error cleaning cause column: {str(e)}")
            print(f"Error occurred at row: {idx if 'idx' in locals() else 'Unknown'}")
            return False

    def clean_and_translate_correction(self):
        """
        Clean and translate correction text from German to English.
        Adds new column 'Correction_Translated' while preserving original 'Correction'.
        """
        try:
            from deep_translator import GoogleTranslator

            # Initialize translator
            translator = GoogleTranslator(source='de', target='en')

            # Create new column for translations
            self.df['Correction_Translated'] = pd.Series(dtype='str')

            def clean_and_translate(text, chunk_size=4500):
                """Helper function to clean and translate text"""
                try:
                    # Handle missing or empty values
                    if pd.isna(text) or str(text).strip() == '':
                        return 'No correction specified'

                    # Clean basic formatting
                    text = str(text).strip()
                    text = ' '.join(text.split())  # Remove extra whitespace

                    # Extract technical information
                    technical_info = {
                        'part_numbers': re.findall(r'PN:?\s*([A-Z0-9-]+)', text, re.IGNORECASE),
                        'measurements': re.findall(r'(\d+(?:\.\d+)?\s*(?:PSI|°F|MPa|bar))', text, re.IGNORECASE),
                        'dates': re.findall(r'\d{1,2}\.\d{1,2}\.\d{2,4}', text)
                    }

                    # Translate text in chunks if needed
                    if len(text) > chunk_size:
                        chunks = [text[i:i + chunk_size] for i in range(0, len(text), chunk_size)]
                        translated = ' '.join(translator.translate(chunk) for chunk in chunks)
                    else:
                        translated = translator.translate(text)

                    # Reinsert technical information
                    for part_number in technical_info['part_numbers']:
                        translated = re.sub(f'PN\s*{part_number}', f'PN: {part_number}', translated,
                                            flags=re.IGNORECASE)
                    for measurement in technical_info['measurements']:
                        if measurement not in translated:
                            translated += f' ({measurement})'

                    return translated.strip()

                except Exception as e:
                    print(f"Error processing text: {str(e)}")
                    return text

            # Process each correction with progress tracking
            print("\nTranslating corrections...")
            total = len(self.df)

            for idx, row in self.df.iterrows():
                if idx % 10 == 0:  # Progress update every 10 records
                    print(f"Processing record {idx + 1} of {total}")

                translated_text = clean_and_translate(row['Correction'])
                self.df.at[idx, 'Correction_Translated'] = translated_text

            # Generate summary
            stats = {
                'Total Records': total,
                'Translated': (self.df['Correction_Translated'] != self.df['Correction']).sum(),
                'Empty/Missing': (self.df['Correction_Translated'] == 'No correction specified').sum()
            }

            print("\nTranslation Summary:")
            for key, value in stats.items():
                print(f"{key}: {value}")

            # Show sample translations
            print("\nSample Translations (First 2):")
            samples = self.df[['Correction', 'Correction_Translated']].head(2)
            for idx, row in samples.iterrows():
                print(f"\nOriginal ({len(row['Correction'])} chars):")
                print(row['Correction'][:150] + "...")
                print(f"\nTranslated ({len(row['Correction_Translated'])} chars):")
                print(row['Correction_Translated'][:150] + "...")

            return True

        except Exception as e:
            print(f"Error in translation process: {str(e)}")
            return False


    def handle_duplicates(self):
        """Handle duplicate records."""
        try:
            # Check for duplicates
            initial_count = len(self.df)
            self.df = self.df.drop_duplicates()
            final_count = len(self.df)

            duplicates_removed = initial_count - final_count
            self.logger.info(f"Removed {duplicates_removed} duplicate records")
        except Exception as e:
            self.logger.error(f"Error handling duplicates: {str(e)}")

    def format_correction(self):
        """Ensure consistent data types across dataset."""
        try:
            # Define expected data types for each column
            dtype_mapping = {
                'Model Year': 'int32',
                'Meter 1 Reading': 'float64',


            }

            # Convert data types
            for column, dtype in dtype_mapping.items():
                if column in self.df.columns:
                    self.df[column] = self.df[column].astype(dtype)

            self.logger.info("Data type formatting completed")
        except Exception as e:
            self.logger.error(f"Error in format correction: {str(e)}")

    def add_quality_flags(self):
        """Add data quality flag columns."""
        try:
            self.df['Model_Year_Imputed'] = self.df['Model Year'].isna()
            self.df['Meter_Reading_Imputed'] = self.df['Meter 1 Reading'].isna()
            self.logger.info("Quality flags added")
        except Exception as e:
            self.logger.error(f"Error adding quality flags: {str(e)}")

    def clean_data(self):
        """Execute all cleaning steps."""
        if not self.load_data():
            return False

        self.inspect_data()
        self.clean_model_year()
        self.clean_meter_reading()
        self.clean_serial_number()
        self.clean_cause_column()
        self.clean_and_translate_correction()
        self.handle_duplicates()
        self.format_correction()
        self.add_quality_flags()

        return True

    def save_cleaned_data(self, output_path):
        """Save cleaned data to file."""
        try:
            self.df.to_excel(output_path, index=False)
            self.logger.info(f"Cleaned data saved to {output_path}")
            return True
        except Exception as e:
            self.logger.error(f"Error saving cleaned data: {str(e)}")
            return False


def main():
    # Initialize and run the data cleaner
    cleaner = DataCleaner("Data for Task 2.xlsx")

    if cleaner.clean_data():
        # Generate summary statistics
        summary_stats = cleaner.df.describe()
        print("\nSummary Statistics:")
        print(summary_stats)

        # Save cleaned data
        cleaner.save_cleaned_data("cleaned_workorderdata.xlsx")



if __name__ == "__main__":
    main()