from openpyxl import load_workbook


def create_sheet(path: str, sheet_name: str, position: int | None = None):
    """Create a new sheet in an existing Excel workbook. Position is an integer index (0-based), Keep it empty to add at the end."""
    try:
        wb = load_workbook(path)
        if sheet_name in wb.sheetnames:
            return f"Sheet '{sheet_name}' already exists in the workbook."
        if position is not None:
            wb.create_sheet(title=sheet_name, index=position)
        else:
            wb.create_sheet(title=sheet_name)
        wb.save(path)
    except Exception as e:
        return "Error creating sheet: " + str(e)
    return f"Sheet '{sheet_name}' created successfully in {path}."

def rename_sheet(path: str, old_name: str, new_name: str):
    """Rename an existing sheet in an Excel workbook."""
    try:
        wb = load_workbook(path)
        if old_name not in wb.sheetnames:
            return f"Sheet '{old_name}' does not exist in the workbook."
        if new_name in wb.sheetnames:
            return f"Sheet '{new_name}' already exists in the workbook."
        sheet = wb[old_name]
        sheet.title = new_name
        wb.save(path)
    except Exception as e:
        return "Error renaming sheet: " + str(e)
    return f"Sheet '{old_name}' renamed to '{new_name}' successfully in {path}."

def list_sheets(path: str):
    """List all sheet names in an existing Excel workbook."""
    try:
        wb = load_workbook(path)
        return f"Sheets in {path}: " + ", ".join(wb.sheetnames)
    except Exception as e:
        return "Error listing sheets: " + str(e)
    
def delete_sheet(path: str, sheet_name: str):
    """Delete a sheet from an existing Excel workbook."""
    try:
        wb = load_workbook(path)
        if sheet_name not in wb.sheetnames:
            return f"Sheet '{sheet_name}' does not exist in the workbook."
        sheet = wb[sheet_name]
        wb.remove(sheet)
        wb.save(path)
    except Exception as e:
        return "Error deleting sheet: " + str(e)
    return f"Sheet '{sheet_name}' deleted successfully from {path}."

def copy_sheet(path: str, source_name: str, target_name: str):
    """Copy a sheet to another with contents within an existing Excel workbook."""
    try:
        wb = load_workbook(path)
        if source_name not in wb.sheetnames:
            return f"Sheet '{source_name}' does not exist in the workbook."
        if target_name in wb.sheetnames:
            return f"Sheet '{target_name}' already exists in the workbook."
        source = wb[source_name]
        target = wb.copy_worksheet(source)
        target.title = target_name
        wb.save(path)
    except Exception as e:
        return "Error copying sheet: " + str(e)
    return f"Sheet '{source_name}' copied to '{target_name}' successfully in {path}."