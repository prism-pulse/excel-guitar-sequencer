import os
import win32com.client as win32

def clean_personal_info():
    root_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    files = [
        os.path.join(root_dir, "Excelギターシーケンサー.xlsm"),
        os.path.join(root_dir, "excel", "Excelギターシーケンサー.xlsm"),
    ]
    
    excel = win32.gencache.EnsureDispatch('Excel.Application')
    excel.Visible = False
    excel.DisplayAlerts = False
    
    try:
        for fpath in files:
            if not os.path.exists(fpath):
                continue
            wb = excel.Workbooks.Open(fpath)
            
            target_props = ["Author", "Last author", "Company", "Manager", "Title", "Subject", "Category", "Keywords", "Comments"]
            for p_name in target_props:
                try:
                    wb.BuiltinDocumentProperties(p_name).Value = ""
                except:
                    pass
            
            try:
                wb.RemovePersonalInformation = True
            except:
                pass
            
            try:
                wb.RemoveDocumentInformation(99)
            except Exception as e:
                print(f"RemoveDocumentInformation note for {fpath}: {e}")
                
            wb.Save()
            wb.Close(False)
            print(f"Cleaned personal info for: {fpath}")
            
    finally:
        excel.Quit()

if __name__ == "__main__":
    clean_personal_info()
