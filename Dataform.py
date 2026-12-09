"""Read campaign metadata from a budget worksheet and its source path."""

import os
import re


def _extract_campaign_id(directory):
    """Return the ID from the first CE followed by four digits in the folder name."""
    folder_name = os.path.basename(os.path.normpath(directory))
    match = re.search(r'CE(\d{4})', folder_name)
    if match:
        return int(match.group(1))
    raise ValueError("The folder name does not contain 'CE' followed by four digits")


class DataForm:
    """Hold a worksheet's DataFrame and the metadata used during cleaning."""

    def __init__(self, df, sheet_name, filepath, filename):
        self.df = df
        self.phase = self.extract_phase_num(sheet_name)
        self.country = self.extract_cell_value('B2')
        self.state = self.extract_province(filename)
        self.campaign_id = self.extract_campaign_id(filepath)
        self.currency = None
        self.exchange_rate = self.extract_cell_value('C6')
        self.round_number = self.phase

    def extract_phase_num(self, name):
        """Read a digit from the final or penultimate character of the sheet name."""
        trimmed_name = name.rstrip()
        if trimmed_name and trimmed_name[-1].isdigit():
            return int(trimmed_name[-1])
        if len(trimmed_name) > 1 and trimmed_name[-2].isdigit():
            return int(trimmed_name[-2])
        return None

    def extract_cell_value(self, cell):
        """Read a single-letter Excel cell reference from the parsed worksheet."""
        col_index = ord(cell[0].upper()) - ord('A')
        # Pandas uses worksheet row 1 as the DataFrame's column labels.
        row_index = int(cell[1:]) - 2
        return self.df.iat[row_index, col_index]

    def extract_campaign_id(self, directory):
        """Read the campaign ID from the source directory name."""
        return _extract_campaign_id(directory)

    def extract_province(self, filename):
        """Read the province before _Template or after the final underscore."""
        try:
            filename_str = str(filename).replace("Copy of ", "")
            print("Modified filename:", filename_str)

            template_index = filename_str.find('_Template')
            print("Index of '_Template':", template_index)
            if template_index != -1:
                print("Index is not -1, extracting substring")
                return filename_str[:template_index]

            last_underscore_index = filename_str.rfind('_')
            if last_underscore_index != -1:
                suffix = filename_str[last_underscore_index + 1:]
                period_index = suffix.find('.')
                if period_index != -1:
                    return suffix[:period_index]
        except Exception as e:
            print(f"Error during extraction: {e}")
        return None
