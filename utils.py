from docx import Document
from docx.shared import Pt
import openpyxl
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from datetime import datetime
from dateutil.relativedelta import relativedelta
from copy import copy
import shutil

class commons:
    def equip_name_converter(self, short):
        if short.startswith("AHU"):
            return "Air Handling Unit"
        elif short.startswith("LAF"):
            return "Laminar Air Flow Unit"
        elif short.startswith("BSC"):
            return "Bio Safety Cabinet"
        elif short.startswith("DPB"):
            return "Dynamic Pass Box"
        elif short.startswith("NA"):
            return "NA"
        elif short.startswith("DHS"):
            return "Dry Heat Sterilizer"
        elif short.startswith("HCB"):
            return "HEPA Cabinet"
        elif short.startswith("CLD"):
            return "Cold Room(2-8)⁰C"
        else:
            return ""

class editor(commons):
    def __init__(self):
        self.f_info = {}
        self.wb2 = openpyxl.load_workbook("Motherbook.xlsx", data_only=True)
        self.raw = self.wb2["Sheet1"]
    
    def update_old_tracker(self, filepath):
        """Collects info about the old tracker from which the certificate should take necessary data"""
        self.wb_prev = openpyxl.load_workbook(filepath, data_only=True)
        self.ws_prev = [i for i in self.wb_prev.worksheets if "1" in i.title][0]
        self.headers = {}
        for cell in self.ws_prev[2]:
            try:
                self.headers[cell.value.strip()] = cell.column
            except Exception as e:
                print("Error:", e)
    
    def read_raw_row(self, row):
        self.f_info["id"] = row[1]
        if row[0] is not None:
            self.f_info["cur_date"] = datetime.strptime(row[0], "%d.%m.%Y")
        self.f_info["length"] = row[8]
        self.f_info["width"] = row[9]
        self.f_info["height"] = row[10]
        self.f_info["min_min"] = row[12]
        self.f_info["min_sec"] = row[13]
        self.f_info["average"] = row[19]
        self.f_info["upstream"] = row[2]
        self.f_info["f_max"] = row[3]
        self.f_info["fs_max"] = row[4]
        self.f_info["stm"] = row[5]
        self.f_info["sts"] = row[6]
    
    def search_tracker(self, ID): # Data of 2024 are irregular, so we need to search by column.
        filter_col = self.headers.get("Filter Code")
        for row in range(3, self.ws_prev.max_row + 1):
            if self.ws_prev.cell(row=row, column=filter_col).value == ID:
                self.f_info["area"] = self.ws_prev.cell(row=row, column=self.headers.get("Area")).value
                self.f_info["room_id"] = self.f_info["id"][0:9]
                self.f_info["room_name"] = self.ws_prev.cell(row=row, column=self.headers.get("Room Name")).value
                self.f_info["equip_ID"] = self.ws_prev.cell(row=row, column=self.headers.get("AHU,LAF & DPB No.")).value
                self.f_info["type"] = self.ws_prev.cell(row=row, column=self.headers.get("AHU/MC/NO")).value
                self.f_info["grade"] = self.ws_prev.cell(row=row, column=self.headers.get("Filter Grade")).value
                self.f_info["efficiency"] = round(self.ws_prev.cell(row=row, column=self.headers.get("Efficiency")).value * 100, 3)
                self.f_info["test_date"] = self.ws_prev.cell(row=row, column=self.headers.get("Test Date")).value
                self.f_info["next_test"] = self.ws_prev.cell(row=row, column=self.headers.get("Next test date")).value
                break
        else:
            print(f"ID {ID} is not found in the old tracker.")
            self.f_info["area"] = ""
            self.f_info["room_id"] = ""
            self.f_info["room_name"] = ""
            self.f_info["equip_ID"] = ""
            self.f_info["type"] = ""
            self.f_info["grade"] = "H-14"
            self.f_info["efficiency"] = 99.995
            self.f_info["test_date"] = ""
            self.f_info["next_test"] = ""
    
    def write_cell(self, t, r, c, content):
        cell = self.doc.tables[t].rows[r].cells[c]
        para = cell.paragraphs[0]
        new_run = para.add_run(content)
        new_run.bold = False
        new_run.font.name = "Arial"
        new_run.font.size = Pt(10)
    
    def write_content(self, issue_no):
        self.write_cell(0, 2, 0, issue_no)
        self.write_cell(3, 1, 0, self.f_info["room_name"])
        self.write_cell(3, 1, 3, self.f_info["room_id"])
        self.write_cell(3, 2, 0, self.equip_name_converter(self.f_info["type"]))
        self.write_cell(3, 2, 2, self.f_info["equip_ID"])
        self.write_cell(3, 4, 0, self.f_info["id"])
        self.write_cell(3, 4, 1, self.f_info["grade"])
        self.write_cell(3, 4, 2, f"{self.f_info["length"]}X{self.f_info["width"]}X{self.f_info["height"]}")
        self.write_cell(3, 4, 5, str(self.f_info["efficiency"]))

        self.write_cell(4, 1, 1, f"{self.f_info["average"]:.2f}")
        self.write_cell(4, 2, 1, str(self.f_info["upstream"]))
        self.write_cell(4, 3, 1, f"{self.f_info["f_max"]:.4f}")
        self.write_cell(4, 4, 1, f"{self.f_info["fs_max"]:.4f}")
        if self.f_info["f_max"] <= 0.01:
            self.write_cell(4, 6, 1, "Pass")
        else:
            self.write_cell(4, 6, 1, "Fail")
        if self.f_info["fs_max"] <= 0.01:
            self.write_cell(4, 7, 1, "Pass")
        else:
            self.write_cell(4, 7, 1, "Fail")
        self.write_cell(4, 8, 1, f"The minimum scanning time for the \
filter is {self.f_info["min_min"]} min {self.f_info["min_sec"]} sec \
and it has been scanned for {self.f_info["stm"]} min {self.f_info["sts"]} sec. \
See the attachment no: 01 for printout of filter leakage test data.")
        self.write_cell(4, 9, 0, datetime.strftime(self.f_info["cur_date"], "%d.%m.%Y"))
        #### For grade C and D 1 year to next calibration
        if self.f_info["test_date"] != "":
            date_diff = relativedelta(self.f_info["next_test"], self.f_info["test_date"])
            new_date = datetime.strftime(self.f_info["cur_date"] + date_diff, "%d.%m.%Y")
        else:
            new_date = ""
        self.write_cell(4, 9, 1, new_date)




class uptrack(commons):
    def __init__(self):
        self.trackers = []
        self.ct = 0 # Current tracker, an integer index
        self.headers = {}
        self.issue_no = None
    
    def select_tracker(self, path):
        "Selects the tracker that needs to be updated"
        # Given tracker is current
        if len(self.trackers) != 0 and self.trackers[self.ct]["path"] == path:
            return
        # Given tracker is not current but it exists in the tracker dict
        for i, j in enumerate(self.trackers):
            if j["path"] == path:
                self.ct = i
                return
        # Neither current nor it exists.
        filename = path.split("\\")[-1]
        shutil.copy2(path + ".xlsx", f"Tracker_DB\\{filename}-{datetime.strftime(datetime.now(), "%d-%m-%Y-%H-%M-%S")}.xlsx")
        temp = {}
        temp["path"] = path
        temp["wb"] = openpyxl.load_workbook(path + ".xlsx")
        #temp["ws"] = temp["wb"]["Sheet1"]
        temp["ws"] = [i for i in temp["wb"].worksheets if "1" in i.title][0]
        self.ct = len(self.trackers)
        self.trackers.append(temp)
    
    def write_cell(self, row, column, value):
        temp = self.trackers[self.ct]["ws"].cell(row=3, column=column)
        target = self.trackers[self.ct]["ws"].cell(row=row, column=column, value=value)
        target.font = copy(temp.font)
        target.border = copy(temp.border)
        target.fill = copy(temp.fill)
        target.number_format = copy(temp.number_format)
        target.protection = copy(temp.protection)
        target.alignment = copy(temp.alignment)

    def update_tracker(self, f_info): # Data of 2025 are regular, so we can use index.
        row = 0
        for i in range(3, self.trackers[self.ct]["ws"].max_row + 1):
            if self.trackers[self.ct]["ws"].cell(row=i, column=1).value != None:
                row = i
            if self.trackers[self.ct]["ws"].cell(row=i, column=7).value == f_info["id"]: # ID already exists in tracker
                #if self.trackers[self.ct]["ws"].cell(row=i, column=16).value == "NO": # ID is up to date
                print("Current date:", f_info["cur_date"])
                print("Last Test date:", self.trackers[self.ct]["ws"].cell(row=i, column=12).value)
                #date_diff = relativedelta(f_info["next_test"], f_info["test_date"]) - relativedelta(months=1)
                #if self.trackers[self.ct]["ws"].cell(row=i, column=12).value + date_diff > f_info["cur_date"]:
                if self.trackers[self.ct]["ws"].cell(row=i, column=12).value == f_info["cur_date"]:
                    print(f"{f_info["id"]} is up to date.")
                    self.issue_no = self.trackers[self.ct]["ws"].cell(row=i, column=17).value
                    return f_info
                # ID is not up to date
                f_info["room_name"] = self.trackers[self.ct]["ws"].cell(row=row, column=3).value # I don't like this, get room name from a RDS, please.
                self.write_cell(row=i,column=8, value=f"{f_info["length"]}x{f_info["width"]}x{f_info["height"]}")
                self.write_cell(row=i,column=9, value=f"{str(f_info["min_min"]).zfill(2)}:{str(f_info["min_sec"]).zfill(2)}")
                self.write_cell(row=i,column=12, value = f_info["cur_date"])
                temp = self.trackers[self.ct]["ws"].cell(row=i, column=17).value.split("-")
                temp2 = temp[0].split("/")
                temp2[-1] = str(int(temp2[-1]) + 1).zfill(2)
                temp[0] = "/".join(temp2)
                self.issue_no = "-".join(temp)
                self.write_cell(row=i, column=17, value=self.issue_no)
                return f_info#Do we need to revalidate Result Field? Check if conditional formatting still applies.
        # ID does not exist
        print(f"Id {f_info["id"]} does not exist, creating new entry at {row-1}")
        prev_height = self.trackers[self.ct]["ws"].row_dimensions[row].height
        self.trackers[self.ct]["ws"].row_dimensions[row+1].height = prev_height
        prev = self.trackers[self.ct]["ws"].cell(row=row, column=1).value
        self.write_cell(row=row+1, column=1, value=prev+1) # Sl No.
        prev = self.trackers[self.ct]["ws"].cell(row=row, column=2).value
        self.write_cell(row=row+1, column=2, value=prev) # Area
        self.write_cell(row=row+1, column=3, value=f_info["room_name"]) # Room name
        self.write_cell(row=row+1, column=4, value=f_info["room_id"]) # Room ID
        self.write_cell(row=row+1, column=5, value=self.equip_name_converter(f_info["type"])) # Equip Name
        self.write_cell(row=row+1, column=6, value=f_info["equip_ID"]) # equip ID
        self.write_cell(row=row+1, column=7, value=f_info["id"]) # Filter Code
        self.write_cell(row=row+1,column=8, value=f"{f_info["length"]}x{f_info["width"]}x{f_info["height"]}")
        self.write_cell(row=row+1,column=9, value=f"{str(f_info["min_min"]).zfill(2)}:{str(f_info["min_sec"]).zfill(2)}")
        self.write_cell(row=row+1, column=10, value=f_info["grade"]) # Grade
        self.write_cell(row=row+1, column=11, value=f_info["efficiency"]/100) # Efficiency
        self.write_cell(row=row+1,column=12, value = f_info["cur_date"])
        if f_info["f_max"] <= 0.01 and f_info["fs_max"] <= 0.01:
            self.write_cell(row=row+1,column=13, value = "Pass")
        else:
            self.write_cell(row=row+1,column=13, value = "Fail")
        prev = self.trackers[self.ct]["ws"].cell(row=row, column=14)
        cur = self.trackers[self.ct]["ws"].cell(row=row+1,column=14)
        t_value = openpyxl.formula.translate.Translator(prev.value, origin=prev.coordinate).translate_formula(cur.coordinate)
        self.write_cell(row=row+1,column=14, value = t_value)
        prev = self.trackers[self.ct]["ws"].cell(row=row, column=15)
        cur = self.trackers[self.ct]["ws"].cell(row=row+1,column=15)
        t_value = openpyxl.formula.translate.Translator(prev.value, origin=prev.coordinate).translate_formula(cur.coordinate)
        self.write_cell(row=row+1,column=15, value = t_value)
        prev = self.trackers[self.ct]["ws"].cell(row=row, column=16)
        cur = self.trackers[self.ct]["ws"].cell(row=row+1,column=16)
        t_value = openpyxl.formula.translate.Translator(prev.value, origin=prev.coordinate).translate_formula(cur.coordinate)
        self.write_cell(row=row+1,column=16, value = t_value)
        prev = self.trackers[self.ct]["ws"].cell(row=row, column=17).value.split("/")
        prev[2] = str(int(prev[2]) + 1).zfill(3)
        self.issue_no = prev[0] + "/"+prev[1] + "/"+prev[2] + "/01-2025"
        self.write_cell(row=row+1, column=17, value=self.issue_no)
        return f_info

    def save_trackers(self): # Try to calculate offsets by matching the actual offset and the given set value
        for i in range(len(self.trackers)): # Keeping the aspect same. Don't overthink.
            img = openpyxl.drawing.image.Image("Transparent.png")
            _from = AnchorMarker(col=3, row=0, colOff=500000, rowOff=10000)
            to = AnchorMarker(col=7, row=1, colOff=-800000, rowOff=-100000)
            img.anchor = TwoCellAnchor(editAs="twoCell", _from=_from, to=to)
            self.trackers[i]["ws"]._images.clear() # Remove the already existing image
            self.trackers[i]["ws"].add_image(img)
            self.trackers[i]["wb"].save(self.trackers[i]["path"]+".xlsx")