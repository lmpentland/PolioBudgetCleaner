"""Transform a parsed budget worksheet into standardized budget rows."""

import re
from pprint import pprint

import pandas as pd

_COST_CATEGORIES = (
    "1. Finger Markers",
    "2. Human resources and incentives",
    "3. Training and Meetings",
    "4. Supplies and Equipment",
    "5. Transportation",
    "6. Social mobilisation and communication",
    "7. Vaccine Management",
    "8. Other Operational Costs",
    "9. PPE Operational Costs",
)
_CATEGORY_LETTERS = tuple("ABCDEFG")
_LETTER_COST_CATEGORIES = dict(zip(_CATEGORY_LETTERS, _COST_CATEGORIES[1:8]))


class PolioCleaner:
    """Apply the campaign template's cleaning rules to a DataForm in place."""

    def __init__(self, sheet):
        self.sheet = sheet
        self.dataframes = []

    def column_1_fix(self, val):
        """Map the first character of a budget code to its cost category."""
        first_char = str(val)[0]
        if first_char.isnumeric():
            try:
                category_number = int(first_char)
            except (ValueError, TypeError, IndexError):
                return val

            # Both 0 and 1 map to Finger Markers.
            return _COST_CATEGORIES[max(category_number, 1) - 1]

        return _LETTER_COST_CATEGORIES.get(first_char)

    def is_valid(self, value):
        """Check whether the value contains only digits and dashes."""
        if pd.isna(value):
            return False
        return bool(re.match(r'^[\d-]+$', str(value)))

    def add_columns(self):
        """Prepend the five campaign metadata columns."""
        budget_rows = self.sheet.df
        num_rows = budget_rows.shape[0]
        metadata = {
            'Campaign ID': [self.sheet.campaign_id] * num_rows,
            'Phase': [self.sheet.phase] * num_rows,
            'Country': [self.sheet.country] * num_rows,
            'State': [self.sheet.state] * num_rows,
            'Round': [self.sheet.round_number] * num_rows,
        }
        metadata_df = pd.DataFrame(metadata)
        result_df = pd.concat([metadata_df, budget_rows], join='inner', axis=1, ignore_index=True)
        pprint(result_df.iloc[:5])
        self.sheet.df = result_df

    def apply_checks_and_modify(self, row):
        """Fill an empty quantity with a dash and decide whether to keep the row."""
        def is_empty(value):
            if pd.isna(value) or value == "":
                return True

        if is_empty(row.iloc[2]) and not is_empty(row.iloc[1]):
            row.iloc[2] = '-'
        return not (is_empty(row.iloc[1]) and is_empty(row.iloc[2]))

    def relabel_columns(self):
        """Assign the output column names in workbook order."""
        df = self.sheet.df
        new_labels = [
            "Campaign ID",
            "Phase",
            "Country",
            "State",
            "Round",
            "Cost Category",
            "Line Item",
            "Quantity",
            "Unit Description",
            "Number of Days",
            "Cost/Unit",
            "Total Cost",
            "Currency",
            "Exchange Rate",
            "Total Costs (USD)",
        ]
        if len(df.columns) != len(new_labels):
            raise ValueError("The number of columns in the DataFrame does not match the number of new labels.")

        df.columns = new_labels
        self.sheet.df = df

    def fill_currency_columns(self):
        """Populate the output with the current USD and exchange-rate defaults."""
        self.sheet.df["Exchange Rate"] = 1
        self.sheet.df['Currency'] = "USD"

    def find_row_index(self, col_index, search_string):
        """Find the first index label in a column that matches the given regex."""
        search_string = str(search_string)
        try:
            column = self.sheet.df.iloc[:, col_index]
            matches = column.astype(str).str.contains(search_string, na=False, regex=True)
            if matches.any():
                return int(matches.idxmax())
        except Exception as e:
            print(f"Error during search: {e}")
        return None

    def remove_category_row(self):
        """Drop category headings identified by whole numbers or A through G."""
        pprint(self.sheet.df.iloc[:6])
        try:
            column = self.sheet.df.iloc[:, 0]
            removal_indices = [
                index
                for index, value in column.items()
                if (isinstance(value, (int, float)) and value % 1 == 0)
                or value in _CATEGORY_LETTERS
            ]
            pprint(f'dropping rows:  {removal_indices}')
            self.sheet.df.drop(index=removal_indices, inplace=True)
        except Exception as e:
            print(f"Error during dropping rows: {e}")

    def extract_data(self):
        """Extract and filter the ten budget columns from worksheet row 9 onward."""
        budget_rows = self.sheet.df.iloc[7:]
        budget_rows = budget_rows.iloc[:, :10]

        print(budget_rows.iloc[:0])
        self.sheet.df = budget_rows.dropna(subset=[budget_rows.columns[1]])

        # Retain the header lookups for their search diagnostics.
        self.find_row_index(0, "Line")
        self.find_row_index(0, "No")
        self.remove_category_row()

        self.sheet.df.iloc[:, 0] = self.sheet.df.iloc[:, 0].apply(self.column_1_fix)
        budget_rows = self.sheet.df
        kept_rows = budget_rows[budget_rows.apply(self.apply_checks_and_modify, axis=1)]
        self.sheet.df = kept_rows.reset_index(drop=True)

    def remove_dashes(self):
        """Replace dashes and missing quantities or unit costs with zero."""
        columns_to_clean = [7, 10]  # Quantity and Cost/Unit

        for index in columns_to_clean:
            column = self.sheet.df.iloc[:, index]
            self.sheet.df.iloc[:, index] = column.replace('-', pd.NA)

        for index in columns_to_clean:
            column = self.sheet.df.iloc[:, index]
            self.sheet.df.iloc[:, index] = column.fillna(0).infer_objects()

    def fix_days(self):
        """Fill missing days, dashes, and text zeroes with one."""
        days_index = 9
        column = self.sheet.df.iloc[:, days_index]
        self.sheet.df.iloc[:, days_index] = column.replace(['-', '0'], pd.NA)
        column = self.sheet.df.iloc[:, days_index]
        self.sheet.df.iloc[:, days_index] = column.fillna(1).infer_objects()

    def clean(self):
        """Run the full worksheet cleaning sequence."""
        self.extract_data()
        pprint(self.sheet.df.iloc[:4])
        self.add_columns()
        self.relabel_columns()
        self.fill_currency_columns()
        self.remove_dashes()
        self.fix_days()
