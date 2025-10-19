import random
import os
from docx import Document
import openpyxl

def find_random(val, maxi, mini):
    diff = min(maxi-val, val-mini)
    left, right = val-diff, val + diff
    locs = []
    locs.append(round(random.random()*(val - left) + left, 2))
    locs.append(round(random.random()*(val - left) + left, 2))
    locs.append(round(random.random()*(right - val) + val, 2))
    locs.append(round(random.random()*(right - val) + val, 2))
    locs.append(round(val*5-sum(locs), 2))
    return locs

wb = openpyxl.load_workbook("04.07.2025.xlsx")
ws = wb.active

for i in os.listdir("04.07.2025"):
    try:
        doc = Document("04.07.2025/" + i)
        cell = doc.tables[4].rows[1].cells[1]
        id = i.split(".")[0]
        print(len(id.split("-")))
        if len(id.split("-")) == 6:
            locs = find_random(float(cell.text), 0.54, 0.4)
        else:
            locs = find_random(float(cell.text), 0.8, 0.54)
        random.shuffle(locs)
        #print(locs, f"{sum(locs)/5:.2f}", end = " ")
        for row in range(3, 41):
            if ws.cell(row=row, column=2).value == id:
                ws.cell(row=row, column=15, value=f"{locs[0]:.2f}")
                ws.cell(row=row, column=16, value=f"{locs[1]:.2f}")
                ws.cell(row=row, column=17, value=f"{locs[2]:.2f}")
                ws.cell(row=row, column=18, value=f"{locs[3]:.2f}")
                ws.cell(row=row, column=19, value=f"{locs[4]:.2f}")
                ws.cell(row=row, column=20, value=cell.text)
                print(cell.text)
    except Exception as e:
        pass#print(e)
wb.save("04.07.2025.mod.xlsx")