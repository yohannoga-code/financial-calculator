# Author: YohanDev
# Financial Calculator — Loan & Investment Excel Generator

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.styles.numbers import FORMAT_CURRENCY_USD_SIMPLE, FORMAT_PERCENTAGE_00
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import DataBarRule, FormulaRule
from openpyxl.chart import PieChart, BarChart, LineChart, Reference

wb = Workbook()
wb.properties.creator = "YohanDev"

# Styles
thin_border = Border(
    left=Side(style='thin', color='CCCCCC'),
    right=Side(style='thin', color='CCCCCC'),
    top=Side(style='thin', color='CCCCCC'),
    bottom=Side(style='thin', color='CCCCCC')
)

header_fill = PatternFill('solid', fgColor='1F4E79')
header_font = Font(bold=True, color='FFFFFF', size=12)
input_fill = PatternFill('solid', fgColor='FFF2CC')
input_font = Font(bold=True, color='0000FF', size=11)
result_fill = PatternFill('solid', fgColor='E2EFDA')
result_font = Font(bold=True, color='006600', size=11)
title_font = Font(bold=True, size=18, color='1F4E79')
subtitle_font = Font(bold=True, size=14, color='1F4E79')
table_header_fill = PatternFill('solid', fgColor='4472C4')
table_header_font = Font(bold=True, color='FFFFFF', size=10)

# ============================================================
# SHEET 1: LOAN CALCULATOR
# ============================================================
ws_loan = wb.active
ws_loan.title = "Loan Calculator"

# Title
ws_loan.merge_cells('B2:G2')
ws_loan['B2'] = "💰 LOAN CALCULATOR"
ws_loan['B2'].font = title_font
ws_loan['B2'].alignment = Alignment(horizontal='center')

ws_loan.merge_cells('B3:G3')
ws_loan['B3'] = "Calculate your monthly payment and total cost"
ws_loan['B3'].font = Font(italic=True, color='666666')
ws_loan['B3'].alignment = Alignment(horizontal='center')

# Input Section
ws_loan['B5'] = "📥 INPUT PARAMETERS"
ws_loan['B5'].font = subtitle_font

input_labels = [
    ('B7', 'Loan Amount ($):'),
    ('B8', 'Annual Interest Rate (%):'),
    ('B9', 'Loan Term (months):'),
]

input_values = [
    ('D7', 50000),
    ('D8', 8.5),
    ('D9', 36),
]

for cell, label in input_labels:
    ws_loan[cell] = label
    ws_loan[cell].font = Font(bold=True)
    ws_loan[cell].alignment = Alignment(horizontal='right')

for cell, value in input_values:
    ws_loan[cell] = value
    ws_loan[cell].fill = input_fill
    ws_loan[cell].font = input_font
    ws_loan[cell].border = thin_border
    ws_loan[cell].alignment = Alignment(horizontal='center')

ws_loan['E7'] = "← Enter loan amount"
ws_loan['E8'] = "← Enter annual rate"
ws_loan['E9'] = "← Enter term in months"
for row in range(7, 10):
    ws_loan[f'E{row}'].font = Font(italic=True, color='888888', size=9)

# Results Section
ws_loan['B11'] = "📊 RESULTS"
ws_loan['B11'].font = subtitle_font

result_labels = [
    ('B13', 'Monthly Payment:'),
    ('B14', 'Total Payment:'),
    ('B15', 'Total Interest:'),
    ('B16', 'Interest Ratio:'),
]

for cell, label in result_labels:
    ws_loan[cell] = label
    ws_loan[cell].font = Font(bold=True)
    ws_loan[cell].alignment = Alignment(horizontal='right')

# Formulas for results
ws_loan['D13'] = '=IF(D9>0,PMT(D8/100/12,D9,-D7),0)'
ws_loan['D14'] = '=D13*D9'
ws_loan['D15'] = '=D14-D7'
ws_loan['D16'] = '=IF(D7>0,D15/D7,0)'

for row in range(13, 17):
    ws_loan[f'D{row}'].fill = result_fill
    ws_loan[f'D{row}'].font = result_font
    ws_loan[f'D{row}'].border = thin_border
    ws_loan[f'D{row}'].alignment = Alignment(horizontal='center')

ws_loan['D13'].number_format = '$#,##0.00'
ws_loan['D14'].number_format = '$#,##0.00'
ws_loan['D15'].number_format = '$#,##0.00'
ws_loan['D16'].number_format = '0.0%'

# Payment Schedule Table
ws_loan['B19'] = "📅 PAYMENT SCHEDULE"
ws_loan['B19'].font = subtitle_font

schedule_headers = ['Month', 'Payment', 'Principal', 'Interest', 'Balance']
for col, header in enumerate(schedule_headers, 2):
    cell = ws_loan.cell(row=21, column=col, value=header)
    cell.fill = table_header_fill
    cell.font = table_header_font
    cell.alignment = Alignment(horizontal='center')
    cell.border = thin_border

# Generate 36 rows of payment schedule with formulas
for i in range(1, 37):
    row = 21 + i
    
    # Month number
    ws_loan.cell(row=row, column=2, value=i).alignment = Alignment(horizontal='center')
    ws_loan.cell(row=row, column=2).border = thin_border
    
    # Payment (monthly payment)
    ws_loan.cell(row=row, column=3, value=f'=IF({i}<=$D$9,$D$13,0)')
    ws_loan.cell(row=row, column=3).number_format = '$#,##0.00'
    ws_loan.cell(row=row, column=3).border = thin_border
    
    # Interest for this month
    if i == 1:
        ws_loan.cell(row=row, column=5, value=f'=IF({i}<=$D$9,$D$7*$D$8/100/12,0)')
    else:
        ws_loan.cell(row=row, column=5, value=f'=IF({i}<=$D$9,F{row-1}*$D$8/100/12,0)')
    ws_loan.cell(row=row, column=5).number_format = '$#,##0.00'
    ws_loan.cell(row=row, column=5).border = thin_border
    
    # Principal (payment - interest)
    ws_loan.cell(row=row, column=4, value=f'=IF({i}<=$D$9,C{row}-E{row},0)')
    ws_loan.cell(row=row, column=4).number_format = '$#,##0.00'
    ws_loan.cell(row=row, column=4).border = thin_border
    
    # Remaining balance
    if i == 1:
        ws_loan.cell(row=row, column=6, value=f'=IF({i}<=$D$9,$D$7-D{row},0)')
    else:
        ws_loan.cell(row=row, column=6, value=f'=IF({i}<=$D$9,MAX(0,F{row-1}-D{row}),0)')
    ws_loan.cell(row=row, column=6).number_format = '$#,##0.00'
    ws_loan.cell(row=row, column=6).border = thin_border

# Add data bar for balance column
data_bar_rule = DataBarRule(
    start_type='num', start_value=0,
    end_type='max',
    color='5B9BD5'
)
ws_loan.conditional_formatting.add('F22:F57', data_bar_rule)

# Summary at bottom
ws_loan['B59'] = "Total Principal:"
ws_loan['C59'] = '=SUM(D22:D57)'
ws_loan['C59'].number_format = '$#,##0.00'
ws_loan['C59'].font = Font(bold=True)

ws_loan['B60'] = "Total Interest:"
ws_loan['C60'] = '=SUM(E22:E57)'
ws_loan['C60'].number_format = '$#,##0.00'
ws_loan['C60'].font = Font(bold=True, color='CC0000')

# Column widths
ws_loan.column_dimensions['A'].width = 3
ws_loan.column_dimensions['B'].width = 22
ws_loan.column_dimensions['C'].width = 14
ws_loan.column_dimensions['D'].width = 14
ws_loan.column_dimensions['E'].width = 14
ws_loan.column_dimensions['F'].width = 14
ws_loan.column_dimensions['G'].width = 20

# ============================================================
# SHEET 2: INVESTMENT CALCULATOR
# ============================================================
ws_invest = wb.create_sheet("Investment Calculator")

# Title
ws_invest.merge_cells('B2:G2')
ws_invest['B2'] = "📈 INVESTMENT CALCULATOR"
ws_invest['B2'].font = title_font
ws_invest['B2'].alignment = Alignment(horizontal='center')

ws_invest.merge_cells('B3:G3')
ws_invest['B3'] = "Calculate compound interest growth"
ws_invest['B3'].font = Font(italic=True, color='666666')
ws_invest['B3'].alignment = Alignment(horizontal='center')

# Input Section
ws_invest['B5'] = "📥 INPUT PARAMETERS"
ws_invest['B5'].font = subtitle_font

invest_labels = [
    ('B7', 'Initial Investment ($):'),
    ('B8', 'Monthly Contribution ($):'),
    ('B9', 'Annual Return Rate (%):'),
    ('B10', 'Investment Period (years):'),
]

invest_values = [
    ('D7', 10000),
    ('D8', 500),
    ('D9', 10),
    ('D10', 20),
]

for cell, label in invest_labels:
    ws_invest[cell] = label
    ws_invest[cell].font = Font(bold=True)
    ws_invest[cell].alignment = Alignment(horizontal='right')

for cell, value in invest_values:
    ws_invest[cell] = value
    ws_invest[cell].fill = input_fill
    ws_invest[cell].font = input_font
    ws_invest[cell].border = thin_border
    ws_invest[cell].alignment = Alignment(horizontal='center')

# Results Section
ws_invest['B12'] = "📊 RESULTS"
ws_invest['B12'].font = subtitle_font

invest_result_labels = [
    ('B14', 'Total Contributions:'),
    ('B15', 'Final Balance:'),
    ('B16', 'Total Earnings:'),
    ('B17', 'Return on Investment:'),
]

for cell, label in invest_result_labels:
    ws_invest[cell] = label
    ws_invest[cell].font = Font(bold=True)
    ws_invest[cell].alignment = Alignment(horizontal='right')

# Formulas
ws_invest['D14'] = '=D7+D8*D10*12'
ws_invest['D15'] = '=FV(D9/100/12,D10*12,-D8,-D7,0)'
ws_invest['D16'] = '=D15-D14'
ws_invest['D17'] = '=IF(D14>0,D16/D14,0)'

for row in range(14, 18):
    ws_invest[f'D{row}'].fill = result_fill
    ws_invest[f'D{row}'].font = result_font
    ws_invest[f'D{row}'].border = thin_border
    ws_invest[f'D{row}'].alignment = Alignment(horizontal='center')

ws_invest['D14'].number_format = '$#,##0.00'
ws_invest['D15'].number_format = '$#,##0.00'
ws_invest['D16'].number_format = '$#,##0.00'
ws_invest['D17'].number_format = '0.0%'

# Yearly Growth Table
ws_invest['B20'] = "📅 YEARLY GROWTH"
ws_invest['B20'].font = subtitle_font

growth_headers = ['Year', 'Contributions', 'Interest', 'Balance']
for col, header in enumerate(growth_headers, 2):
    cell = ws_invest.cell(row=22, column=col, value=header)
    cell.fill = table_header_fill
    cell.font = table_header_font
    cell.alignment = Alignment(horizontal='center')
    cell.border = thin_border

# Generate 20 years of growth
for i in range(1, 21):
    row = 22 + i
    
    # Year
    ws_invest.cell(row=row, column=2, value=i).alignment = Alignment(horizontal='center')
    ws_invest.cell(row=row, column=2).border = thin_border
    
    # Total Contributions this year
    ws_invest.cell(row=row, column=3, value=f'=IF({i}<=$D$10,$D$7+$D$8*12*{i},"")')
    ws_invest.cell(row=row, column=3).number_format = '$#,##0'
    ws_invest.cell(row=row, column=3).border = thin_border
    
    # Balance at end of year
    ws_invest.cell(row=row, column=5, value=f'=IF({i}<=$D$10,FV($D$9/100/12,{i}*12,-$D$8,-$D$7,0),"")')
    ws_invest.cell(row=row, column=5).number_format = '$#,##0'
    ws_invest.cell(row=row, column=5).border = thin_border
    ws_invest.cell(row=row, column=5).font = Font(bold=True)
    
    # Interest earned
    ws_invest.cell(row=row, column=4, value=f'=IF({i}<=$D$10,E{row}-C{row},"")')
    ws_invest.cell(row=row, column=4).number_format = '$#,##0'
    ws_invest.cell(row=row, column=4).border = thin_border
    ws_invest.cell(row=row, column=4).font = Font(color='006600')

# Add data bar for balance
data_bar_invest = DataBarRule(
    start_type='num', start_value=0,
    end_type='max',
    color='70AD47'
)
ws_invest.conditional_formatting.add('E23:E42', data_bar_invest)

# Comparison box
ws_invest['G5'] = "💡 POWER OF COMPOUND INTEREST"
ws_invest['G5'].font = Font(bold=True, size=11, color='1F4E79')

ws_invest['G7'] = "Without interest:"
ws_invest['H7'] = '=D14'
ws_invest['H7'].number_format = '$#,##0'

ws_invest['G8'] = "With compound interest:"
ws_invest['H8'] = '=D15'
ws_invest['H8'].number_format = '$#,##0'
ws_invest['H8'].font = Font(bold=True, color='006600')

ws_invest['G9'] = "Extra earnings:"
ws_invest['H9'] = '=D16'
ws_invest['H9'].number_format = '$#,##0'
ws_invest['H9'].font = Font(bold=True, color='FF6600')

# Column widths
ws_invest.column_dimensions['A'].width = 3
ws_invest.column_dimensions['B'].width = 24
ws_invest.column_dimensions['C'].width = 16
ws_invest.column_dimensions['D'].width = 16
ws_invest.column_dimensions['E'].width = 16
ws_invest.column_dimensions['F'].width = 3
ws_invest.column_dimensions['G'].width = 24
ws_invest.column_dimensions['H'].width = 16

# ============================================================
# SHEET 3: COMPARISON
# ============================================================
ws_compare = wb.create_sheet("Quick Compare")

ws_compare.merge_cells('B2:E2')
ws_compare['B2'] = "⚖️ QUICK LOAN COMPARISON"
ws_compare['B2'].font = title_font
ws_compare['B2'].alignment = Alignment(horizontal='center')

ws_compare['B4'] = "Compare up to 3 loan offers"
ws_compare['B4'].font = Font(italic=True, color='666666')

# Headers
compare_headers = ['Parameter', 'Loan A', 'Loan B', 'Loan C']
for col, header in enumerate(compare_headers, 2):
    cell = ws_compare.cell(row=6, column=col, value=header)
    cell.fill = table_header_fill
    cell.font = table_header_font
    cell.alignment = Alignment(horizontal='center')
    cell.border = thin_border

# Input rows
compare_params = [
    ('Loan Amount ($)', 30000, 30000, 30000),
    ('Interest Rate (%)', 6.5, 7.0, 5.9),
    ('Term (months)', 48, 60, 36),
]

for i, (param, a, b, c) in enumerate(compare_params, 7):
    ws_compare.cell(row=i, column=2, value=param).font = Font(bold=True)
    ws_compare.cell(row=i, column=2).border = thin_border
    
    for col, val in [(3, a), (4, b), (5, c)]:
        cell = ws_compare.cell(row=i, column=col, value=val)
        cell.fill = input_fill
        cell.font = input_font
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin_border

# Result rows
result_params = [
    ('Monthly Payment', '=IF(C9>0,PMT(C8/100/12,C9,-C7),0)', '=IF(D9>0,PMT(D8/100/12,D9,-D7),0)', '=IF(E9>0,PMT(E8/100/12,E9,-E7),0)'),
    ('Total Payment', '=C11*C9', '=D11*D9', '=E11*E9'),
    ('Total Interest', '=C12-C7', '=D12-D7', '=E12-E7'),
]

for i, (param, a, b, c) in enumerate(result_params, 11):
    ws_compare.cell(row=i, column=2, value=param).font = Font(bold=True)
    ws_compare.cell(row=i, column=2).border = thin_border
    
    for col, formula in [(3, a), (4, b), (5, c)]:
        cell = ws_compare.cell(row=i, column=col, value=formula)
        cell.fill = result_fill
        cell.font = result_font
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin_border
        cell.number_format = '$#,##0.00'

# Best option indicator
ws_compare['B15'] = "🏆 Best Option:"
ws_compare['B15'].font = Font(bold=True, size=12)
ws_compare['C15'] = '=IF(C13<=MIN(C13,D13,E13),"✓ BEST","")'
ws_compare['D15'] = '=IF(D13<=MIN(C13,D13,E13),"✓ BEST","")'
ws_compare['E15'] = '=IF(E13<=MIN(C13,D13,E13),"✓ BEST","")'

for col in [3, 4, 5]:
    ws_compare.cell(row=15, column=col).font = Font(bold=True, color='006600', size=12)
    ws_compare.cell(row=15, column=col).alignment = Alignment(horizontal='center')

# Column widths
ws_compare.column_dimensions['A'].width = 3
ws_compare.column_dimensions['B'].width = 20
ws_compare.column_dimensions['C'].width = 16
ws_compare.column_dimensions['D'].width = 16
ws_compare.column_dimensions['E'].width = 16

# Save
wb.save('/home/claude/financial_calculator.xlsx')
print("✓ Financial Calculator created: financial_calculator.xlsx")
