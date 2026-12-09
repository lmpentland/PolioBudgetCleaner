"""Launch the folder picker and run the campaign workbook cleaner."""

import os
import tkinter as tk
from tkinter import filedialog

from ExcelProcessor import ExcelProcessor

initial_dir = os.path.normpath("C:/Users/MikePentland/Polio/PBC/data")

if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()

    data_dir = filedialog.askdirectory(
        title="Select campaign data DIRECTORY",
        initialdir=initial_dir,
    )
    xl_processor = ExcelProcessor(data_dir)

    for file in xl_processor.xl_files:
        xl_processor.process_file(file)

    xl_processor.concat_xlsx_files()
