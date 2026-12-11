"""
-------------------------------------------------------------------------
   Source: Geocoding-GoogleMaps-ThroughURL, wf_geocode (picker idea from
       GetAddressFromCEP, ViaCep_engine.select_source)
   Name: cm_excel_picker
   Purpose: Returns the values of one column of an Excel file, asking the
       person only for what was not given or was not found: the file (a
       file dialog), then the sheet, the table and the column (numbered
       menus in the console).
   Context: Console scripts started with a double-click, where the input
       may be a dropped file, a default name, or nothing at all.
   Technique: Each choice tries the given value first and stays silent when
       it works; a missing or wrong value opens the question instead. A
       choice with a single option is taken without asking. Tables are
       Excel's named tables (ListObjects); without one, the whole sheet is
       read with row 1 as the header.
   Requirements:
       - openpyxl
       - tkinter (ships with Python on Windows) for the file dialog; without
         it, the path is typed in the console

   Parameters:
       - bv_vPath: the .xlsx path, or None to ask
       - bv_vSheet: the sheet name, or None (asked when there are several)
       - bv_vTable: a table name, cWholeSheet for the whole sheet, or None
         (asked when the sheet has tables)
       - bv_vColumn: the header name (case and spaces ignored), or None
   Notes: Returns {vPath, vSheet, vTable, vColumn, arValues}; arValues holds
       the non-empty cells as trimmed strings, in sheet order. Raises
       ValueError when the person cancels the file dialog.

   Version: 261211
-------------------------------------------------------------------------
"""

import os
from typing import Optional

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

cWholeSheet = "-"
cWholeSheetLabel = "<whole sheet, row 1 = header>"
arExcelFileTypes = [("Excel", "*.xlsx *.xlsm"), ("All files", "*.*")]


def fnPickColumnValues(
    bv_vPath: Optional[str] = None,
    bv_vSheet: Optional[str] = None,
    bv_vTable: Optional[str] = None,
    bv_vColumn: Optional[str] = None,
) -> dict:
    """Return the chosen column's values and every choice made, given or asked."""
    vPath = bv_vPath if bv_vPath and os.path.isfile(bv_vPath) else _fnAskPath(bv_vPath)
    sWorkbook = load_workbook(vPath, data_only=True)
    vSheet = bv_vSheet or _fnFindTableSheet(sWorkbook, bv_vTable)
    vSheet = _fnChoose("Sheets", sWorkbook.sheetnames, vSheet)
    sSheet = sWorkbook[vSheet]

    arTables = list(sSheet.tables.keys())
    vTable = cWholeSheet
    if arTables and bv_vTable != cWholeSheet:
        vTable = _fnChoose("Tables in this sheet", arTables + [cWholeSheetLabel], bv_vTable)
        vTable = cWholeSheet if vTable == cWholeSheetLabel else vTable
    vMinCol, vMinRow, vMaxCol, vMaxRow = (
        (1, 1, sSheet.max_column, sSheet.max_row) if vTable == cWholeSheet
        else range_boundaries(sSheet.tables[vTable].ref)
    )

    arHeaders = [
        "" if vValue is None else str(vValue).strip()
        for vValue in next(sSheet.iter_rows(min_row=vMinRow, max_row=vMinRow,
                                            min_col=vMinCol, max_col=vMaxCol, values_only=True))
    ]
    vColumn = _fnChoose("Columns", arHeaders, bv_vColumn)
    vColIndex = vMinCol + arHeaders.index(vColumn)
    arValues = [
        str(vValue).strip()
        for (vValue,) in sSheet.iter_rows(min_row=vMinRow + 1, max_row=vMaxRow,
                                          min_col=vColIndex, max_col=vColIndex, values_only=True)
        if vValue is not None and str(vValue).strip()
    ]
    return {"vPath": vPath, "vSheet": vSheet, "vTable": vTable, "vColumn": vColumn, "arValues": arValues}


def _fnFindTableSheet(bv_sWorkbook, bv_vTable: Optional[str]) -> Optional[str]:
    """Table names are unique in a workbook, so a table alone is enough to find its sheet."""
    if not bv_vTable or bv_vTable == cWholeSheet:
        return None
    for sSheet in bv_sWorkbook.worksheets:
        for vTable in sSheet.tables.keys():
            if vTable.lower() == bv_vTable.strip().lower():
                return sSheet.title
    return None


def _fnAskPath(bv_vTriedPath: Optional[str]) -> str:
    if bv_vTriedPath:
        print(f"File not found: {bv_vTriedPath}")
    print("Choose the Excel file...")
    try:
        import tkinter as tk
        from tkinter import filedialog
    except ImportError:
        return _fnAskTypedPath()
    sRoot = tk.Tk()
    sRoot.withdraw()
    sRoot.attributes("-topmost", True)  # otherwise the dialog may open behind the console
    vPath = filedialog.askopenfilename(title="Choose the Excel file", filetypes=arExcelFileTypes, parent=sRoot)
    sRoot.destroy()
    if not vPath:
        raise ValueError("no file chosen")
    return vPath


def _fnAskTypedPath() -> str:
    while True:
        vPath = input("Path of the Excel file: ").strip().strip('"')
        if os.path.isfile(vPath):
            return vPath
        print("  File not found, try again.")


def _fnChoose(bv_vTitle: str, bv_arOptions: list, bv_vGiven: Optional[str]) -> str:
    """The given option when it exists (case and spaces ignored), the only option, or the person's pick."""
    if bv_vGiven:
        for vOption in bv_arOptions:
            if vOption.strip().lower() == bv_vGiven.strip().lower():
                return vOption
        print(f"'{bv_vGiven}' was not found in {bv_vTitle.lower()}.")
    if len(bv_arOptions) == 1:
        return bv_arOptions[0]
    print(f"\n{bv_vTitle}:")
    for z, vOption in enumerate(bv_arOptions, start=1):
        print(f"  {z}) {vOption}")
    while True:
        vAnswer = input("Type the number or the name: ").strip()
        if vAnswer.isdigit() and 1 <= int(vAnswer) <= len(bv_arOptions):
            return bv_arOptions[int(vAnswer) - 1]
        for vOption in bv_arOptions:
            if vAnswer and vOption.strip().lower() == vAnswer.lower():
                return vOption
        print("  Not an option, try again.")


"""
-------------
Usage Example
-------------

dtPick = fnPickColumnValues("input.xlsx", bv_vColumn="Address")   # asks only the sheet/table if needed
dtPick = fnPickColumnValues()                                      # asks everything
# {'vPath': 'input.xlsx', 'vSheet': 'Sheet1', 'vTable': '-', 'vColumn': 'Address',
#  'arValues': ['Rua Exemplo, 100, Cidade - UF', ...]}
"""

"""
-------------
Requirements list
-------------

openpyxl
"""
