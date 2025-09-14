from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule
from openpyxl.styles import PatternFill, Font

def add_conditional_formatting(file_path, sheet_name, cell_range, rule_type="cellIs", operator=None, formula=None, style=None, color_scale=None):
    """
    Add conditional formatting to a cell range in an Excel sheet.

    Args:
        file_path (str): Path to the Excel file.
        sheet_name (str): Name of the sheet.
        cell_range (str): Target range in A1 notation (e.g., "A1:A10").
        rule_type (str): Type of rule ("cellIs", "formula", "colorScale").
        operator (str): Comparison operator for cellIs rules ("greaterThan", "lessThan", "equal", etc.).
        formula (list[str]): Formula(s) for the rule (e.g., ["10"] or ["ISBLANK(A1)"]).
        style (dict): Dict describing style, e.g. {"font": {"color": "FF0000"}, "fill": {"fgColor": "FFFF00"}}.
        color_scale (dict): Dict for color scale rule with "start", "mid", "end" colors in hex.
    """
    try:
        wb = load_workbook(file_path)
        if sheet_name not in wb.sheetnames:
            return f"Sheet {sheet_name} does not exist in {file_path}."
        ws = wb[sheet_name]

        if rule_type == "cellIs" and operator and formula:
            fill = PatternFill(start_color=style.get("fill", {}).get("fgColor", "0000FF"),
                               end_color=style.get("fill", {}).get("fgColor", "0000FF"),
                               fill_type="solid") if style and "fill" in style else None
            font = Font(**style.get("font")) if style and "font" in style else None

            ws.conditional_formatting.add(
                cell_range,
                CellIsRule(operator=operator, formula=formula, fill=fill, font=font)
            )

        elif rule_type == "formula" and formula:
            fill = PatternFill(start_color=style.get("fill", {}).get("fgColor", "FFFFFF"),
                               end_color=style.get("fill", {}).get("fgColor", "FFFFFF"),
                               fill_type="solid") if style and "fill" in style else None
            font = Font(**style.get("font")) if style and "font" in style else None

            ws.conditional_formatting.add(
                cell_range,
                FormulaRule(formula=formula, fill=fill, font=font)
            )

        elif rule_type == "colorScale" and color_scale:
            ws.conditional_formatting.add(
                cell_range,
                ColorScaleRule(start_type="min", start_color=color_scale["start"],
                               mid_type="percentile", mid_value=50, mid_color=color_scale["mid"],
                               end_type="max", end_color=color_scale["end"])
            )

        else:
            return f"Unsupported rule_type: {rule_type}"

        wb.save(file_path)
        return f"Conditional formatting added to {cell_range} in {sheet_name}."
    except Exception as e:
        return f"Error adding conditional formatting: {e}"
