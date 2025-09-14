from openpyxl import load_workbook


def read_cell_value(path: str, sheet_name: str, cell: str):
    """Read the value of a specific cell in an Excel sheet. the cell is specified in A1 notation."""
    try:
        wb = load_workbook(path, data_only=True)
        sheet = wb[sheet_name]
        return sheet[cell].value
    except Exception as e:
        return "Error reading cell value: " + str(e)


def read_cell_formula(path: str, sheet_name: str, cell: str):
    """Read the formula of a specific cell in an Excel sheet. Returns the value if the cell does not contain a formula. the cell is specified in A1 notation."""
    try:
        wb = load_workbook(path, data_only=False)
        sheet = wb[sheet_name]
        return sheet[cell].value
    except Exception as e:
        return "Error reading cell formula: " + str(e)


def write_cell_value(path: str, sheet_name: str, cell: str, value):
    """Write a value to a specific cell in an Excel sheet. the cell is specified in A1 notation."""
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        try:
            value = float(value)
        except ValueError:
            pass
        sheet[cell] = value
        wb.save(path)
        return f"Value '{value}' written to cell {cell} in sheet '{sheet_name}'."
    except Exception as e:
        return "Error writing cell value: " + str(e)


def write_cell_formula(path: str, sheet_name: str, cell: str, formula: str):
    """Write a formula to a specific cell in an Excel sheet. the cell is specified in A1 notation.
    To reference cell B5 from a sheet named Sales Data, you would type: =$SalesData.B5. 
    If the sheet name has spaces, you will need to put it in single quotes. For example: =$'January Sales'.C3
    """
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        if not formula.startswith('='):
            formula = '=' + formula
        sheet[cell] = formula
        wb.save(path)
        return f"Formula '{formula}' written to cell {cell} in sheet '{sheet_name}'."
    except Exception as e:
        return "Error writing cell formula: " + str(e)


def clear_cell(path: str, sheet_name: str, cell: str):
    """Clear the content of a specific cell in an Excel sheet. the cell is specified in A1 notation."""
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        sheet[cell] = None
        wb.save(path)
        return f"Cell {cell} in sheet '{sheet_name}' cleared."
    except Exception as e:
        return "Error clearing cell: " + str(e)


def copy_cell(path: str, sheet_name: str, source_cell: str, target_cell: str):
    """Copy the content of one cell to another in an Excel sheet. the cells are specified in A1 notation."""
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        sheet[target_cell] = sheet[source_cell].value
        wb.save(path)
        return f"Content from cell {source_cell} copied to cell {target_cell} in sheet '{sheet_name}'."
    except Exception as e:
        return "Error copying cell content: " + str(e)


def move_cell(path: str, sheet_name: str, source_cell: str, target_cell: str):
    """Move the content of one cell to another in an Excel sheet. the cells are specified in A1 notation."""
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        sheet[target_cell] = sheet[source_cell].value
        sheet[source_cell] = None
        wb.save(path)
        return f"Content from cell {source_cell} moved to cell {target_cell} in sheet '{sheet_name}'."
    except Exception as e:
        return "Error moving cell content: " + str(e)


def merge_cells(path: str, sheet_name: str, cell_range: str):
    """Merge a range of cells in an Excel sheet. the cells are specified in A1:C3 notation."""
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        sheet.merge_cells(cell_range)
        wb.save(path)
        return f"Cells from {cell_range} merged in sheet '{sheet_name}'."
    except Exception as e:
        return "Error merging cells: " + str(e)


def unmerge_cells(path: str, sheet_name: str, cell_range: str):
    """Unmerge a range of cells in an Excel sheet. the cells are specified in A1:C3 notation."""
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        sheet.unmerge_cells(cell_range)
        wb.save(path)
        return f"Cells from {cell_range} unmerged in sheet '{sheet_name}'."
    except Exception as e:
        return "Error unmerging cells: " + str(e)
