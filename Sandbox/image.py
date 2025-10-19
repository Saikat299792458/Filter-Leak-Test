from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU, cm_to_EMU
import os

wb = load_workbook("temp.xlsx")
ws = wb.active
row = 1
if os.path.exists('logo.png'):
    img = Image('logo.png')
    h, w = img.height, img.width
    print(cm_to_EMU(h), h)
    print(cm_to_EMU(w), w)
    size = XDRPositiveSize2D(pixels_to_EMU(w), cm_to_EMU(h))
    # Calculated number of cells width or height from cm into EMUs
    cellh = lambda x: cm_to_EMU((x * 49.77)/99)
    cellw = lambda x: cm_to_EMU((x * (18.65-1.71))/10)

    # Want to place image in row 5 (6 in excel), column 2 (C in excel)
    # Also offset by half a column.

    marker = AnchorMarker(col=0, colOff=cellw(0.5), row=0, rowOff=cellh(1))
    img.anchor = OneCellAnchor(_from=marker, ext=size)

    ws.add_image(img)
else:
    ws.cell(row=row, column=3).value = "Image not found"

wb.save("output.xlsx")