from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment


def _iter_cells(sheet, cell_or_range: str):
    """Yield all cells from a single cell or a range (e.g., 'A1' or 'A1:C3')."""
    if ":" in cell_or_range:
        for row in sheet[cell_or_range]:
            for cell in row:
                yield cell
    else:
        yield sheet[cell_or_range]


def set_font(path: str, sheet_name: str, cell_or_range: str, font_name="Arial",
             bold=False, italic=False, underline=False,
             size=11, color="000000"):
    """Set font style for a cell or range of cells.
    color is an 8 or 6 hex string (e.g., 'FF0000' or 'FFFF0000' for red).
    """
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        font_obj = Font(
            name=font_name,
            bold=bold,
            italic=italic,
            underline="single" if underline else None,
            size=size,
            color=color
        )
        for cell in _iter_cells(sheet, cell_or_range):
            cell.font = font_obj
        wb.save(path)
        return f"Font updated for {cell_or_range} in sheet '{sheet_name}'."
    except Exception as e:
        return "Error setting font: " + str(e)


def set_fill_color(path: str, sheet_name: str, cell_or_range: str, fg_color="FFFF00"):
    """Set background fill color for a cell or range of cells.
    fg_color is an 8 or 6 hex string (e.g., 'FF0000' or 'FFFF0000' for red).
    """
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        fill_obj = PatternFill(start_color=fg_color, end_color=fg_color, fill_type="solid")
        for cell in _iter_cells(sheet, cell_or_range):
            cell.fill = fill_obj
        wb.save(path)
        return f"Fill color '{fg_color}' applied to {cell_or_range}."
    except Exception as e:
        return "Error setting fill color: " + str(e)


def set_border(path: str, sheet_name: str, cell_or_range: str, style, color="000000"):
    """Set border style for a cell or range of cells.
    style: str - One of 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot','mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'
    color is an 8 or 6 hex string (e.g., 'FF0000' or 'FFFF0000' for red).
    """
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        border_style = Side(style=style, color=color)
        border_obj = Border(left=border_style, right=border_style, top=border_style, bottom=border_style)
        for cell in _iter_cells(sheet, cell_or_range):
            cell.border = border_obj
        wb.save(path)
        return f"Border '{style}' applied to {cell_or_range}."
    except Exception as e:
        return "Error setting border: " + str(e)


def set_alignment(path: str, sheet_name: str, cell_or_range: str,
                  horizontal="center", vertical="center", wrap_text=False):
    """Set alignment for a cell or range of cells."""
    try:
        wb = load_workbook(path)
        sheet = wb[sheet_name]
        align_obj = Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap_text)
        for cell in _iter_cells(sheet, cell_or_range):
            cell.alignment = align_obj
        wb.save(path)
        return f"Alignment applied to {cell_or_range}."
    except Exception as e:
        return "Error setting alignment: " + str(e)
