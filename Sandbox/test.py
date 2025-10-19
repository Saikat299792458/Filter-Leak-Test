import openpyxl

wb1 = openpyxl.load_workbook("New Trackers/08.03.BBS 2025.xlsx")
wb2 = openpyxl.load_workbook("Previous Trackers/08.03.BBS 2024.xlsx")
ws1 = wb1.active
ws2 = wb2.active
for i in range(3, ws1.max_row+1):
    for j in range(3, ws2.max_row+1):
        cell7 = ws1.cell(row=i, column=7).value
        if cell7 != None and cell7 == ws2.cell(row=j, column=7).value:
            if ws2.cell(row=j, column=6).value.startswith("AHU"):
                ws1.cell(row=i, column=5, value= "Air Handling Unit")
            elif ws2.cell(row=j, column=6).value.startswith("LAF"):
                ws1.cell(row=i, column=5, value= "Laminar Air Flow Unit")
            elif ws2.cell(row=j, column=6).value.startswith("BSC"):
                ws1.cell(row=i, column=5, value= "Bio Safety Cabinet")
            elif ws2.cell(row=j, column=6).value.startswith("DPB"):
                ws1.cell(row=i, column=5, value= "Dynamic Pass Box")
            elif ws2.cell(row=j, column=6).value.startswith("NA"):
                ws1.cell(row=i, column=5, value= "NA")
            elif ws2.cell(row=j, column=6).value.startswith("DHS"):
                ws1.cell(row=i, column=5, value= "Dry Heat Sterilizer")
            elif ws2.cell(row=j, column=6).value.startswith("HCB"):
                ws1.cell(row=i, column=5, value= "HEPA Cabinet")
            elif ws2.cell(row=j, column=6).value.startswith("CLD"):
                ws1.cell(row=i, column=5, value= "Cold Storage")

wb1.save("hola.xlsx")