import os
import subprocess
import win32com.client as win32

def close_excel():
    try:
        excel = win32.GetActiveObject("Excel.Application")
        for wb in list(excel.Workbooks):
            try:
                wb.Close(SaveChanges=False)
            except:
                pass
        excel.Quit()
        print("Closed active Excel COM instances.")
    except Exception as e:
        print(f"No active Excel COM object or error: {e}")

    try:
        subprocess.run(["taskkill", "/f", "/im", "EXCEL.EXE"], capture_output=True)
        print("Killed remaining EXCEL.EXE processes.")
    except Exception as e:
        print(f"Taskkill note: {e}")

if __name__ == "__main__":
    close_excel()
