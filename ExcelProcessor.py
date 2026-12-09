"""Read source workbooks and write the combined campaign workbook."""

import os
import warnings
import zipfile

import pandas as pd

# Load the existing Excel and XML dependencies when the processor is imported.
import openpyxl
import lxml.etree as ET

from Dataform import DataForm, _extract_campaign_id
from PolioCleaner import PolioCleaner

# Worksheet names are matched exactly, including trailing spaces.
query_list = [
    "SIAs-0SIAs-0 ",
    "SIAs-1",
    "SIAs-1 ",
    "SIAs-2",
    "SIAs-2 ",
    "SIAs-3",
    "Additional Request (RD1)",
    "Additional Request (RD2)",
    "Round 0",
    "Round 1",
]

warnings.filterwarnings(
    "ignore",
    category=UserWarning,
    message="Cannot parse header or footer so it will be ignored",
)


class ExcelProcessor:
    """Manage input and output workbooks for one campaign directory."""

    def __init__(self, data_directory):
        self.directory = os.path.normpath(data_directory)
        self.clean_directory = os.path.join(self.directory, 'clean')
        if not os.path.exists(self.clean_directory):
            os.makedirs(self.clean_directory)
        self.campaign_id = self.extract_campaign_id()
        self.xl_files = [f for f in os.listdir(self.directory) if f.endswith('.xlsx')]

    def extract_campaign_id(self):
        """Read the campaign ID from the selected directory name."""
        return _extract_campaign_id(self.directory)

    def process_file(self, filename):
        """Clean the matching worksheets and write a per-file workbook."""
        cleaned_sheets = []
        filepath = os.path.join(self.directory, filename)
        if not filename.endswith('.xlsx'):
            raise ValueError("must have a .xlsx extension.")

        try:
            with pd.ExcelFile(filepath, engine='openpyxl') as xls:
                for sheet_name in xls.sheet_names:
                    if sheet_name in query_list:
                        print(f'sheet name: {sheet_name}')
                        df = xls.parse(sheet_name=sheet_name)
                        sheet = DataForm(df, sheet_name, self.directory, filename)
                        cleaner = PolioCleaner(sheet)
                        cleaner.clean()
                        cleaned_sheets.append(cleaner.sheet.df)
        except zipfile.BadZipFile:
            print(f"File {filename} contains sensitivity tag or is opened elsewhere")
            print(f'ERROR: {filename} EXCLUDED FROM DATASET')
            return
        except Exception as e:
            print(f"Failed to save {filename} due to {e}")
            return

        self.save_excel(cleaned_sheets, filename)

    def save_excel(self, df_list, filename):
        """Write a workbook with all cleaned worksheets on the temp sheet."""
        if not os.path.exists(self.clean_directory):
            os.makedirs(self.clean_directory)
            print(f"'clean' directory created at: {self.clean_directory}")
        output = os.path.join(self.clean_directory, filename)
        combined_df = pd.concat(df_list, ignore_index=True)
        combined_df['Phase'] = combined_df['Phase'].astype(int)

        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            combined_df.to_excel(writer, sheet_name='temp', index=False)
        print(f"{filename} data saved with sheet name 'temp'")

    def concat_xlsx_files(self):
        """Combine the workbooks in clean and remove the intermediate files."""
        df_list = []
        files = [f for f in os.listdir(self.clean_directory) if f.endswith('.xlsx')]
        for file in files:
            file_path = os.path.join(self.clean_directory, file)
            df = pd.read_excel(file_path, engine='openpyxl')
            df_list.append(df)

        combined_df = pd.concat(df_list, ignore_index=True)
        output_path = os.path.join(self.clean_directory, f"{self.campaign_id}_clean.xlsx")

        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            combined_df.to_excel(writer, sheet_name=f"{self.campaign_id}", index=False)
        print(f"{self.campaign_id} excel files have been combined and saved to {output_path}")
        self.remove_original_xlsx_files()

    def remove_original_xlsx_files(self):
        """Delete intermediates from clean and keep files ending in _clean.xlsx."""
        files = [f for f in os.listdir(self.clean_directory) if f.endswith('.xlsx')]
        for file in files:
            if not file.endswith('_clean.xlsx'):
                file_path = os.path.join(self.clean_directory, file)
                os.remove(file_path)
                print(f"Removed {file}")
            print(f"Temporaray files removed from {self.clean_directory}")

    def extract_additional_budget_request(self, xls_file):
        """Read the first worksheet whose name contains 'update', ignoring case."""
        for sheet_name in xls_file.sheet_names:
            if 'update' in sheet_name.lower():
                return xls_file.parse(sheet_name)

        print("No sheet containing the word 'update' was found.")
        return None

    def clean_additional_budget_request(self, df):
        """Slice the additional request table and return None."""
        start_row = df[df.iloc[:, 0] == 'A'].index[0]
        empty_count = 0
        end_row = start_row

        for i in range(start_row + 1, len(df)):
            if pd.isna(df.iloc[i, 0]):
                empty_count += 1
                if empty_count == 3:
                    end_row = i
                    break
            else:
                empty_count = 0

        _extracted_df = df.iloc[start_row:end_row, :12]
