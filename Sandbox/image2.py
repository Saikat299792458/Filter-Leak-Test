from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.utils import get_column_letter
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
import os

wb = load_workbook("temp.xlsx")
ws = wb.active
row = 1
total_width = 0
for col in range(2, 7):
    col_letter = get_column_letter(col)
    col_width = ws.column_dimensions[col_letter].width
    total_width += col_width
height = ws.row_dimensions[1].height
print(height, total_width)

# Calculate the image width and height
img = Image('logo.png')
h, w = img.height, img.width
print(h, w)

row_offset = (height*10*10000)/100 # 10% = 10*10000
print(row_offset)
# Intense Calculation
aspect = w/h
new_imheight = (h*80)/100 # -20%, 10% on both sides
new_imwidth = new_imheight * aspect
print("New: ", new_imheight, new_imwidth)
col_offset = 1000000 #(((w - new_imwidth)/w)*100)*10000 + 3000000
print(row_offset, col_offset)

if os.path.exists('logo.png'):
    img = Image('logo.png')

    # Use TwoCellAnchor with offsets for precise positioning and sizing (do some experiment)
    _from = AnchorMarker(col=2, row=row - 1, colOff=col_offset, rowOff=row_offset)
    to = AnchorMarker(col=7, row=row, colOff=-col_offset, rowOff=-row_offset)
    img.anchor = TwoCellAnchor(editAs="twoCell", _from=_from, to=to)

    ws.add_image(img)
else:
    ws.cell(row=row, column=3).value = "Image not found"

wb.save("output.xlsx")