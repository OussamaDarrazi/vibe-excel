from openpyxl import load_workbook

def write_row_to_excel(file_path, sheet_name, row_index, row_data):
    """Write values to a specific row in an Excel sheet.
       row_index is the row number (1-based).
       row_data should be a list of values.
    """
    try:
        workbook = load_workbook(filename=file_path)
        if sheet_name not in workbook.sheetnames:
            return f"Sheet {sheet_name} does not exist in {file_path}."
        sheet = workbook[sheet_name]

        for col_index, value in enumerate(row_data, start=1):
            try:
                value = float(value)
            except ValueError:
                pass
            sheet.cell(row=row_index, column=col_index, value=value)

        workbook.save(filename=file_path)
        return f"Row {row_index} written to {file_path} in sheet {sheet_name}."
    except Exception as e:
        return f"Error writing row to Excel file: {e}"


def write_column_to_excel(file_path, sheet_name, col_index, col_data, start_row=1):
    """Write values to a specific column in an Excel sheet.
       col_index is the column number (1 = A, 2 = B, etc.).
       col_data should be a list of values.
       start_row specifies where to begin writing (default = 1).
    """
    try:
        workbook = load_workbook(filename=file_path)
        if sheet_name not in workbook.sheetnames:
            return f"Sheet {sheet_name} does not exist in {file_path}."
        sheet = workbook[sheet_name]

        for i, value in enumerate(col_data, start=start_row):
            try:
                value = float(value)
            except ValueError:
                pass
            sheet.cell(row=i, column=col_index, value=value)

        workbook.save(filename=file_path)
        return f"Column {col_index} written starting at row {start_row} in {file_path}, sheet {sheet_name}."
    except Exception as e:
        return f"Error writing column to Excel file: {e}"


def read_row_from_excel(file_path, sheet_name, row_index):
    """Read all values from a specific row in an Excel sheet.
       row_index is the row number (1-based).
       Returns a list of values.
    """
    try:
        workbook = load_workbook(filename=file_path, data_only=True)
        if sheet_name not in workbook.sheetnames:
            return f"Sheet {sheet_name} does not exist in {file_path}."
        sheet = workbook[sheet_name]
        values = [cell.value for cell in sheet[row_index]]
        return values
    except Exception as e:
        return f"Error reading row from Excel file: {e}"


def read_column_from_excel(file_path, sheet_name, col_index):
    """Read all values from a specific column in an Excel sheet.
       col_index is the column number (1 = A, 2 = B, etc.).
       Returns a list of values.
    """
    try:
        workbook = load_workbook(filename=file_path, data_only=True)
        if sheet_name not in workbook.sheetnames:
            return f"Sheet {sheet_name} does not exist in {file_path}."
        sheet = workbook[sheet_name]
        values = [sheet.cell(row=i, column=col_index).value for i in range(1, sheet.max_row + 1)]
        return values
    except Exception as e:
        return f"Error reading column from Excel file: {e}"