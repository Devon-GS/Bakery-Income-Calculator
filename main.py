import os
import pandas as pd
from tkinter import filedialog
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Border, Side, Alignment, Protection, Font

# =================================================================================
# 								SETUP
# =================================================================================

# Open Other expenses file
print('Updating Other Expenses...')
os.system('start "EXCEL.EXE" "Reports/Other Expenses.csv"')
input('Done Updating?')

file_oe = 'Reports/Other Expenses.csv'
df_oe = pd.read_csv(file_oe)

for x in df_oe.values:
	if x[0] == "Salaries":
		salaries = x[1]
	else:
		waste = x[1]

# Open Income and Purchases
# Select file
cwd = os.getcwd()
file_in = filedialog.askopenfile(mode='r', title='Bakery Monthly Income', initialdir=cwd)
file_ex = filedialog.askopenfile(mode='r', title='Bakery Monthly Expenses', initialdir=cwd)

# file_in = 'Reports/Monthly Summary Forecourt & Shop - By Category.csv'
# file_ex = 'Reports/Stock Purchases Detail - By Category.csv'

# Sort Data From Income CSV
df_in = pd.read_csv(file_in, skiprows=1)

filter_in = df_in.iloc[:, [0, 1, 2, 3]].values.tolist()

filter_in_list = []
for x in filter_in:
	item_name = str(x[0]).strip()
	qty_sold = str(x[1]).strip()
	cost_of_sales = str(x[2]).strip()
	sales = str(x[3]).strip()
	if item_name != 'nan' and item_name != 'Cat':
		if item_name == 'FD&BEV':
			filter_in_list.append([item_name, qty_sold, cost_of_sales, sales])

# Sort Data From Expence CSV
df = pd.read_csv(file_ex, skiprows=1)

filter = df.iloc[:, [4, 6]].values.tolist()

filter_list = []

for x in filter:
	item_name = str(x[0]).strip()
	amount = str(x[1]).strip()
	if item_name != 'nan' and item_name != 'Cat':
		filter_list.append([item_name, amount])


# Add All Other Veg and Consumable Purchases
other_items = ['ONION (RM)',
                'TOMATOS (RM)',
                'MUSHROOMS (PIZZA)',
                'VEG (LETTUS ETC) (20)',
                'BAKERY SAUCE',
                'BAKERY CONSUMABLES',
                'BAKERY OIL'
                ]

# Get The Totals Of Other Amounts
other_items_totals = {}

for name in other_items:
	other_items_totals[name] = 0.0

for x in filter_list:
	name = x[0]
	amount = x[1]
	if name in other_items:
		other_items_totals[name] += float(amount)
		

# =================================================================================
# 								WRITE TO EXCEL BOOK
# =================================================================================

user = input("Please type month you are working on: ")

# Sort data for input
for x in filter_in_list:
	qty_sold = str(x[1])
	cost_of_sales = str(x[2])
	sales = str(x[3])

# Excel workbook formating
font = Font(bold=True,
                underline='single',
            )

font_b = Font(bold=True)

alignment = Alignment(horizontal='center')

border_total = Border(top=Side(border_style='thin',
                            color='FF000000'),
                    bottom=Side(border_style='double',
                                color='FF000000')
                )

border_sub_total = Border(top=Side(border_style='thin',
                            color='FF000000'),
                    bottom=Side(border_style='thin',
                                color='FF000000')
                )
# Create excel workbook
file = os.path.exists('Monthly Bakery Income Statement.xlsx')

if file:
   wb = load_workbook('Monthly Bakery Income Statement.xlsx')
   ws = wb.active

   # Find last column  
   col = ws.max_column
   col_l = get_column_letter(col + 1)

   # Headings
   ws[f'{col_l}1'] = user.capitalize()

   # Amounts
   ws[f'{col_l}2'] = float(sales)
   ws[f'{col_l}3'] = float(cost_of_sales)
   ws[f'{col_l}4'] = f"={col_l}2-{col_l}3"

   ws[f'{col_l}6'] = salaries
   ws[f'{col_l}7'] = waste 

   ws[f'{col_l}9'] = f'={col_l}4-{col_l}6-{col_l}7'

   ws[f'{col_l}13'] = other_items_totals['ONION (RM)']
   ws[f'{col_l}14'] = other_items_totals['TOMATOS (RM)']
   ws[f'{col_l}15'] = other_items_totals['MUSHROOMS (PIZZA)']
   ws[f'{col_l}16'] = other_items_totals['VEG (LETTUS ETC) (20)']
   ws[f'{col_l}17'] = other_items_totals['BAKERY SAUCE']
   ws[f'{col_l}18'] = other_items_totals['BAKERY CONSUMABLES']
   ws[f'{col_l}19'] = other_items_totals['BAKERY OIL']
   ws[f'{col_l}21'] = f'=sum({col_l}13:{col_l}19)'

   # Styles
   ws[f'{col_l}1'].font = font

   ws[f'{col_l}4'].border = border_sub_total
   ws[f'{col_l}9'].border = border_total
   ws[f'{col_l}21'].border = border_total

   ws.column_dimensions[f'{col_l}'].width = 9.04

   ws[f'{col_l}9'].font = font_b
   ws[f'{col_l}21'].font = font_b

   ws[f'{col_l}1'].alignment = alignment
   ws[f'{col_l}2'].alignment = alignment
   ws[f'{col_l}3'].alignment = alignment
   ws[f'{col_l}4'].alignment = alignment

   ws[f'{col_l}6'].alignment = alignment
   ws[f'{col_l}7'].alignment = alignment

   ws[f'{col_l}9'].alignment = alignment

   ws[f'{col_l}13'].alignment = alignment
   ws[f'{col_l}14'].alignment = alignment
   ws[f'{col_l}15'].alignment = alignment
   ws[f'{col_l}16'].alignment = alignment
   ws[f'{col_l}17'].alignment = alignment
   ws[f'{col_l}18'].alignment = alignment
   ws[f'{col_l}19'].alignment = alignment

   ws[f'{col_l}21'].alignment = alignment

   ws[f'{col_l}2'].number_format = "#,##0.00"
   ws[f'{col_l}3'].number_format = "#,##0.00"
   ws[f'{col_l}4'].number_format = "#,##0.00"

   ws[f'{col_l}6'].number_format = "#,##0.00"
   ws[f'{col_l}7'].number_format = "#,##0.00"

   ws[f'{col_l}9'].number_format = "#,##0.00"

   ws[f'{col_l}13'].number_format = "#,##0.00"
   ws[f'{col_l}14'].number_format = "#,##0.00"
   ws[f'{col_l}15'].number_format = "#,##0.00"
   ws[f'{col_l}16'].number_format = "#,##0.00"
   ws[f'{col_l}17'].number_format = "#,##0.00"
   ws[f'{col_l}18'].number_format = "#,##0.00"
   ws[f'{col_l}19'].number_format = "#,##0.00"

   ws[f'{col_l}21'].number_format = "#,##0.00"

   # Save File 
   wb.save("Monthly Bakery Income Statement.xlsx")

else:
	wb = Workbook()
	ws = wb.active

	# Headings
	ws['B1'] = user.capitalize()

	ws['A2'] = 'Total Sales (Ex VAT)' 
	ws['A3'] = 'Cost Of Sales' 
	ws['A4'] = 'Gross Profit'
	
	ws['A6'] = 'Salaries'
	ws['A7'] = 'Waste'

	ws['A9'] = 'Total Income/(Loss)'

	ws['A12'] = 'VEG EXPENSES'
	ws['A13'] = 'Onions'
	ws['A14'] = 'Tomatos'
	ws['A15'] = 'Mushrooms'
	ws['A16'] = 'Lettus'
	ws['A17'] = 'Sauces'
	ws['A18'] = 'Consumables'
	ws['A19'] = 'Oil'

	ws['A21'] = 'Total VEG Expense'
	
	# Amounts
	ws['B2'] = float(sales)
	ws['B3'] = float(cost_of_sales)
	ws['B4'] = "=B2-B3"


	ws['B6'] = salaries
	ws['B7'] = waste 

	ws['B9'] = '=B4-B6-B7'

	ws['B13'] = other_items_totals['ONION (RM)']
	ws['B14'] = other_items_totals['TOMATOS (RM)']
	ws['B15'] = other_items_totals['MUSHROOMS (PIZZA)']
	ws['B16'] = other_items_totals['VEG (LETTUS ETC) (20)']
	ws['B17'] = other_items_totals['BAKERY SAUCE']
	ws['B18'] = other_items_totals['BAKERY CONSUMABLES']
	ws['B19'] = other_items_totals['BAKERY OIL']
	ws['B21'] = '=sum(B13:B19)'

    # Styles
	ws['B1'].font = font
	
	ws['B4'].border = border_sub_total
	ws['B9'].border = border_total
	ws['B21'].border = border_total

	ws.column_dimensions['A'].width = 18.75
	ws.column_dimensions['B'].width = 9.04

	ws['B9'].font = font_b
	ws['B21'].font = font_b
	
	ws['B1'].alignment = alignment
	ws['B2'].alignment = alignment
	ws['B3'].alignment = alignment
	ws['B4'].alignment = alignment

	ws['B6'].alignment = alignment
	ws['B7'].alignment = alignment

	ws['B9'].alignment = alignment

	ws['B13'].alignment = alignment
	ws['B14'].alignment = alignment
	ws['B15'].alignment = alignment
	ws['B16'].alignment = alignment
	ws['B17'].alignment = alignment
	ws['B18'].alignment = alignment
	ws['B19'].alignment = alignment

	ws['B21'].alignment = alignment

	ws["B2"].number_format = "#,##0.00"
	ws["B3"].number_format = "#,##0.00"
	ws["B4"].number_format = "#,##0.00"

	ws["B6"].number_format = "#,##0.00"
	ws["B7"].number_format = "#,##0.00"

	ws["B9"].number_format = "#,##0.00"

	ws["B13"].number_format = "#,##0.00"
	ws["B14"].number_format = "#,##0.00"
	ws["B15"].number_format = "#,##0.00"
	ws["B16"].number_format = "#,##0.00"
	ws["B17"].number_format = "#,##0.00"
	ws["B18"].number_format = "#,##0.00"
	ws["B19"].number_format = "#,##0.00"

	ws["B21"].number_format = "#,##0.00"
	
	# Save File 
	wb.save("Monthly Bakery Income Statement.xlsx")