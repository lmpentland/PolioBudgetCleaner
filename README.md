# Polio Budget Cleaner

Polio Budget Cleaner combines campaign budget worksheets from Excel workbooks
into a single campaign workbook.

## Run the cleaner

Run these commands in a Python 3.11 virtual environment with Tkinter. The
versions below were used for verification.

```powershell
python -m pip install numpy==1.26.4 pandas==1.5.1 openpyxl==3.1.5 lxml==5.3.0
python main.py
```

In the folder picker, select the directory containing the source `.xlsx` files.
The directory name must contain `CE` immediately followed by four digits
such as `CE1234`. The cleaner reads that directory directly and saves the
combined workbook as `clean/1234_clean.xlsx`, with `1234` as the sheet name.

The combine step reads every `.xlsx` workbook already in `clean`, including
any previous combined workbook. After writing the output, it keeps files ending
in `_clean.xlsx` and deletes the other `.xlsx` files from `clean`.

## Workbook conventions

Worksheet names are matched exactly, including the spaces inside the quotes.

```text
"SIAs-0SIAs-0 "
"SIAs-1"
"SIAs-1 "
"SIAs-2"
"SIAs-2 "
"SIAs-3"
"Additional Request (RD1)"
"Additional Request (RD2)"
"Round 0"
"Round 1"
```

- The country comes from cell `B2`. After trimming trailing whitespace from the
  worksheet name, the cleaner takes the last or second-to-last character as the
  phase digit and uses it for the round as well.
- The province comes from the workbook filename. The cleaner removes `Copy of `,
  then uses the text before `_Template` or the text after the final underscore
  up to the first period.
- Budget data starts on worksheet row 9 and uses columns `A` through `J`.
- The output uses `USD` for currency and `1` for the exchange rate.

## Code layout

- `main.py` opens the folder picker and runs the campaign workflow.
- `ExcelProcessor.py` reads the source files and writes the Excel output.
- `Dataform.py` holds the worksheet and extracts campaign metadata.
- `PolioCleaner.py` filters budget rows and applies the output column rules.
