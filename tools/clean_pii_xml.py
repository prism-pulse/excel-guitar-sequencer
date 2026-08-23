import zipfile
import os
import shutil
import tempfile

def clean_xlsm_metadata(xlsm_path):
    if not os.path.exists(xlsm_path):
        return
    temp_dir = tempfile.mkdtemp()
    try:
        with zipfile.ZipFile(xlsm_path, 'r') as z:
            z.extractall(temp_dir)
        
        core_xml_path = os.path.join(temp_dir, 'docProps', 'core.xml')
        if os.path.exists(core_xml_path):
            clean_core = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title></dc:title>
  <dc:subject></dc:subject>
  <dc:creator></dc:creator>
  <cp:lastModifiedBy></cp:lastModifiedBy>
  <cp:revision>1</cp:revision>
</cp:coreProperties>"""
            with open(core_xml_path, 'w', encoding='utf-8') as f:
                f.write(clean_core)
        
        app_xml_path = os.path.join(temp_dir, 'docProps', 'app.xml')
        if os.path.exists(app_xml_path):
            with open(app_xml_path, 'r', encoding='utf-8', errors='ignore') as f:
                app_content = f.read()
            app_content = app_content.replace('<Company>.*?</Company>', '<Company></Company>')
            app_content = app_content.replace('<Manager>.*?</Manager>', '<Manager></Manager>')
            with open(app_xml_path, 'w', encoding='utf-8') as f:
                f.write(app_content)

        backup_path = xlsm_path + ".bak"
        shutil.copy2(xlsm_path, backup_path)
        
        with zipfile.ZipFile(xlsm_path, 'w', zipfile.ZIP_DEFLATED) as new_z:
            for root, dirs, files in os.walk(temp_dir):
                for f in files:
                    file_full = os.path.join(root, f)
                    arcname = os.path.relpath(file_full, temp_dir)
                    new_z.write(file_full, arcname)
        
        if os.path.exists(backup_path):
            os.remove(backup_path)
            
        print(f"Cleaned metadata XML for: {xlsm_path}")
    finally:
        shutil.rmtree(temp_dir)

if __name__ == "__main__":
    root = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    clean_xlsm_metadata(os.path.join(root, "Excelギターシーケンサー.xlsm"))
    clean_xlsm_metadata(os.path.join(root, "excel", "Excelギターシーケンサー.xlsm"))
