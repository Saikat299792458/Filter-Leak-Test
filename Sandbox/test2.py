import openpyxl
from copy import copy

wb = openpyxl.load_workbook("temp.xlsx")
ws = wb.active

def write_cell(row, column, value):
    temp = ws.cell(row=3, column=column)
    target = ws.cell(row=row, column=column, value=value)
    target.font = copy(temp.font)
    target.border = copy(temp.border)
    target.fill = copy(temp.fill)
    target.number_format = copy(temp.number_format)
    target.protection = copy(temp.protection)
    target.alignment = copy(temp.alignment)

def apply_formatting(column):
    col = openpyxl.utils.get_column_letter(column)
    #cell = f"{col}261"
    #formula = f'ISNUMBER(SEARCH("Laminar Air Flow Unit", {cell}))'
    green = openpyxl.styles.PatternFill(start_color="C6EFCE", end_color="C6EFCE",fill_type="solid")
    rule=openpyxl.formatting.rule.Rule(type='containsText', text="Laminar Air Flow Unit", stopIfTrue=True)
    rule.dxf=openpyxl.styles.differential.DifferentialStyle(fill=green)
    ran = f"{col}4:{col}9"
    print(ran)
    ws.conditional_formatting.add(ran, rule)

def main():
    write_cell(261, 13, "Pass")
    #apply_formatting(5)
    wb.save("temp_mod.xlsx")


if __name__ == "__main__":
    main()