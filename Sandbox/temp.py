from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.utils import get_column_letter
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
import os

# Calculate cell width and height
wb = load_workbook("temp.xlsx")
ws = wb.active
cell_width = 0
for col in range(2, 7):
    col_letter = get_column_letter(col)
    col_width = ws.column_dimensions[col_letter].width
    cell_width += col_width
cell_height = ws.row_dimensions[1].height
print(cell_height, cell_width)

# Calculate the image width, height and aspect ratio
img = Image('logo.png')
h, w = img.height, img.width
aspect = w/h
print(h, w)

# Intense Calculation
EMU_per_height = 10000 # Calibrate these values
EMU_per_width = 50000
cell_height_emu = cell_height * EMU_per_height
cell_width_emu = cell_width * EMU_per_width
row_offset = cell_height_emu * 10/100
Im_new_height_emu = cell_height_emu*80/100
Im_new_width_emu = Im_new_height_emu * aspect
col_offset = (cell_width_emu - Im_new_width_emu)/2
print(row_offset, col_offset)


row=1
# Use TwoCellAnchor with offsets for precise positioning and sizing (do some experiment)
_from = AnchorMarker(col=2, row=row - 1, colOff=col_offset, rowOff=row_offset)
to = AnchorMarker(col=7, row=row, colOff=-col_offset, rowOff=-row_offset)
img.anchor = TwoCellAnchor(editAs="twoCell", _from=_from, to=to)
ws.add_image(img)

wb.save("output.xlsx")