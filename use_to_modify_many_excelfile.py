#find the all file in directory and pass the name to the function to
#quickly update many
#spreadsheet
import openpyxl as xl

def wordbook(input_filename):
    from openpyxl.chart import BarChart, Reference
    wb = xl.load_workbook(input_filename)  # excel file name
    sheet = wb['Sheet1']

    for i in range(2, sheet.max_row + 1):
        cell = sheet.cell(i, 3)
        corrected_price = cell.value * 0.9
        # wants to store in new cell
        # cell create first
        corrected_cell = sheet.cell(i, 4)
        corrected_cell.value = corrected_price

    required_value_chart = Reference(sheet,
                                     min_row=2,
                                     max_row=sheet.max_row + 1,
                                     min_col=4,
                                     max_col=4)
    chart = BarChart()
    chart.add_data(required_value_chart)
    sheet.add_chart(chart, 'e2')  # position of a chart

    wb.save(input_filename)  # no harm to actual excel file

