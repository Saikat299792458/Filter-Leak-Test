import utils
from docx import Document
from datetime import datetime
import os

def main():
    edit = utils.editor()
    ut = utils.uptrack()
    path = os.getcwd() + "\\"
    for row in edit.raw.iter_rows(min_row=3, values_only=True):
        edit.read_raw_row(row) # Update f_info with raw data
        ID = edit.f_info["id"]
        print(ID)
        if ID == None:
            continue
        if ID.startswith("09-05"): # Viral Bulk Suite
            vbs = "3. Viral Bulk Suite\\VALIDATION & CALIBRATION TRACKER AT VBS\\Hepa filter test tracker\\2025\\"
            edit.update_old_tracker(path + vbs + "Previous\\VBS Hepa Filter 24.xlsx")
            ut.select_tracker(path + vbs + "Filter Leakage Test Tracker (VBS)- From July") # Put filename, not extension here
        elif ID.startswith("08-03"): # Bacterial Bulk Suite
            bbs = "2. Bacterial Bulk Suite\\VALIDATION & CALIBRATION TRACKER OF BBS\\hepa filter tracker\\2025\\"
            edit.update_old_tracker(path + bbs + "Previous\\Previous BBS HEPA Filter Leakage Test Tracker.xlsx")
            ut.select_tracker(path + bbs + "Filter Leakage Test Tracker (BBS) from july")
        elif ID.startswith("04-02"): # Microbiology
            mbs = "4. Microbiology, QC, QA\\Hepa filter test tracker\\2025\\"
            edit.update_old_tracker(path + mbs + "Previous\\Fill Finish, Microbiology (Previous).xlsx")
            ut.select_tracker(path + mbs + "Filter Leakage Test Tracker (Microbiology) - From July")
        elif ID.startswith("01-01"): # Production
            prd = "1. Production\\1. VALIDATION & CALIBRATION TRACKERS-VACCINE\\Hepa filter test tracker\\2025\\"
            edit.update_old_tracker(path + prd + "Previous\\x Previous Fill Finish HEPA 2025.xlsx")
            ut.select_tracker(path + prd + "Filter Leakage Test Tracker (Fill Finish) - From July")
        elif ID.startswith("05-04"): # Engineering
            eng = "6. Engineering, HR\\Hepa filter test tracker\\2025\\"
            edit.update_old_tracker(path + eng + "Previous\\x Fill Finish, Previous Engineering, HRD.xlsx")
            ut.select_tracker(path + eng + "Filter Leakage Test Tracker (Engineering, HRD) - From July")
        elif ID.startswith("06-02"): # Animal House
            anm = "7. Animal house\\VALIDATION & CALIBRATION TRACKER\\hepa filter test tracker\\2025\\"
            edit.update_old_tracker(path + anm + "Previous\\Previous Animal house HEPA Filter Leakage Test Tracker.xlsx")
            ut.select_tracker(path + anm + "Filter Leakage Test Tracker (Animal House) - From July")
        else:
            raise FileNotFoundError(f"No tracker found for {ID}.")
        edit.search_tracker(ID) # Update f_info with tracker data
        edit.f_info = ut.update_tracker(edit.f_info) # Generates Issue Number, also changes the room name if data exists
        edit.doc = Document("template.docx")
        edit.write_content(ut.issue_no)
        pat = "Certificates/" +  datetime.strftime(edit.f_info["cur_date"], "%d.%m.%Y")
        if not os.path.exists(pat):
            os.makedirs(pat)
        edit.doc.save(pat + "/" + ID + ".docx")
    ut.save_trackers()

if __name__ == "__main__":
    main()
