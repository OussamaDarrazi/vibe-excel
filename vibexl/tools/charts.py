from openpyxl import load_workbook
from openpyxl.chart import LineChart, BarChart, PieChart, ScatterChart, Reference

def add_line_chart(file_path, sheet_name, data_range, categories_range, title="Line Chart"):
    """Create a line chart from a data range and insert into the sheet.
        The data range should include the header row.
    """
    try:
        wb = load_workbook(file_path)
        ws = wb[sheet_name]

        data = Reference(worksheet=ws, range_string=data_range)
        cats = Reference(worksheet=ws, range_string=categories_range)

        chart = LineChart()
        chart.title = title
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)

        ws.add_chart(chart)
        wb.save(file_path)
        return f"Line chart added to {sheet_name}"
    except Exception as e:
        return f"Error creating line chart: {e}"


def add_bar_chart(file_path, sheet_name, data_range, categories_range, title="Bar Chart"):
    """Create a bar chart from a data range and insert into the sheet.
        The data range should include the header row.
    """
    try:
        wb = load_workbook(file_path)
        ws = wb[sheet_name]

        data = Reference(worksheet=ws, range_string=data_range)
        cats = Reference(worksheet=ws, range_string=categories_range)

        chart = BarChart()
        chart.title = title
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)

        ws.add_chart(chart)
        wb.save(file_path)
        return f"Bar chart added to {sheet_name}"
    except Exception as e:
        return f"Error creating bar chart: {e}"


def add_pie_chart(file_path, sheet_name, data_range, categories_range, title="Pie Chart"):
    """Create a pie chart from a data range and insert into the sheet.
        The data range should include the header row.
    """
    try:
        wb = load_workbook(file_path)
        ws = wb[sheet_name]

        data = Reference(worksheet=ws, range_string=data_range)
        cats = Reference(worksheet=ws, range_string=categories_range)

        chart = PieChart()
        chart.title = title
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)

        ws.add_chart(chart)
        wb.save(file_path)
        return f"Pie chart added to {sheet_name}"
    except Exception as e:
        return f"Error creating pie chart: {e}"


def add_scatter_chart(file_path, sheet_name, x_range, y_range, title="Scatter Chart"):
    """Create a scatter chart from x and y ranges and insert into the sheet."""
    try:
        wb = load_workbook(file_path)
        ws = wb[sheet_name]

        x_values = Reference(worksheet=ws, range_string=x_range)
        y_values = Reference(worksheet=ws, range_string=y_range)

        chart = ScatterChart()
        chart.title = title
        chart.add_data(y_values, titles_from_data=True)
        chart.set_categories(x_values)

        ws.add_chart(chart)
        wb.save(file_path)
        return f"Scatter chart added to {sheet_name}."
    except Exception as e:
        return f"Error creating scatter chart: {e}"
