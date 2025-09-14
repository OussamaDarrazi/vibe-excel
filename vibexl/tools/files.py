from openpyxl import Workbook


def create_workbook(path: str):
    """Create a new Excel workbook at the specified path. The path can either be absolute or relative."""
    try:
        wb = Workbook()
        wb.save(path)
    except Exception as e:
        return "Error creating workbook: " + str(e)
    return f"Workbook created successfully at {path}."

def rename_workbook(old_path: str, new_path: str):
    """Rename an existing Excel workbook."""
    import os
    try:
        if not os.path.exists(old_path):
            return f"Workbook '{old_path}' does not exist."
        if os.path.exists(new_path):
            return f"Workbook '{new_path}' already exists."
        os.rename(old_path, new_path)
    except Exception as e:
        return "Error renaming workbook: " + str(e)
    return f"Workbook renamed from '{old_path}' to '{new_path}' successfully."

def delete_workbook(path: str):
    """Delete an existing Excel workbook."""
    import os
    try:
        if not os.path.exists(path):
            return f"Workbook '{path}' does not exist."
        os.remove(path)
    except Exception as e:
        return "Error deleting workbook: " + str(e)
    return f"Workbook '{path}' deleted successfully."

def list_workbooks(directory: str):
    """List all Excel workbooks in the specified directory."""
    import os
    try:
        files = os.listdir(directory)
        excel_files = [f for f in files if f.endswith('.xlsx') or f.endswith('.xlsm') or f.endswith('.xltx') or f.endswith('.xltm')]
        return f"Excel workbooks in '{directory}': " + ", ".join(excel_files)
    except Exception as e:
        return "Error listing workbooks: " + str(e)