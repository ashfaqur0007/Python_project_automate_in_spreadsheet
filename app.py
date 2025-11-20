#####modify spreadsheet/excel file
####D column update price after giving 90% discount 0.9
import openpyxl as xl
#how to add a chart
from openpyxl.chart import BarChart,Reference
#BarChart and Reference class
#openpyxl is a package and chart module
####xl as a alias
wb = xl.load_workbook('transactions(2).xlsx')#excel file name
sheet = wb['Sheet1']
####Sheet1 here S is big letter case sensitive letter

####how to excess the cell
##cell1=sheet['b1']
##print(cell1.value)
###### b no column and 1 no row indicate
###another way to access the cell

#cell1 = sheet.cell(1, 1)
#print(cell1.value)


####now iterate all over the row and multiply with 0.9
####how to find out number of rows
##row_find=sheet.max_row
##print(row_find)
for i in range(2,sheet.max_row+1):
    cell=sheet.cell(i,3)
    corrected_price=cell.value*0.9
    #wants to store in new cell
    #cell create first
    corrected_cell=sheet.cell(i,4)
    corrected_cell.value=corrected_price


required_value_chart=Reference(sheet,
                          min_row=2,
                          max_row=sheet.max_row+1,
                          min_col=4,
                          max_col=4)
chart=BarChart()
chart.add_data(required_value_chart)
sheet.add_chart(chart,'e2')#position of a chart

wb.save('transactions_test.xlsx')#no harm to actual excel file

