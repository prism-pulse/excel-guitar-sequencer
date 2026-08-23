import os
import zipfile
import shutil

def create_release_zip():
    root_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    release_dir = os.path.join(root_dir, "releases")
    os.makedirs(release_dir, exist_ok=True)
    
    zip_filename = "ExcelGuitar_v1.0.zip"
    zip_filepath = os.path.join(release_dir, zip_filename)
    
    temp_pack_dir = os.path.join(release_dir, "ExcelGuitar_v1.0")
    if os.path.exists(temp_pack_dir):
        shutil.rmtree(temp_pack_dir)
    os.makedirs(temp_pack_dir, exist_ok=True)
    
    # 1. Excelギターシーケンサー.xlsm
    src_xlsm = os.path.join(root_dir, "Excelギターシーケンサー.xlsm")
    if not os.path.exists(src_xlsm):
        src_xlsm = os.path.join(root_dir, "excel", "Excelギターシーケンサー.xlsm")
    shutil.copy2(src_xlsm, os.path.join(temp_pack_dir, "Excelギターシーケンサー.xlsm"))
    
    # 2. generate_midi_from_excel_text.py
    src_py = os.path.join(root_dir, "generate_midi_from_excel_text.py")
    shutil.copy2(src_py, os.path.join(temp_pack_dir, "generate_midi_from_excel_text.py"))
    
    # 3. settings.ini
    src_ini = os.path.join(root_dir, "settings.ini")
    shutil.copy2(src_ini, os.path.join(temp_pack_dir, "settings.ini"))
    
    # 4. Manual.txt
    src_manual = os.path.join(root_dir, "Manual.txt")
    if os.path.exists(src_manual):
        shutil.copy2(src_manual, os.path.join(temp_pack_dir, "Manual.txt"))
        
    # 5. LICENSE
    src_license = os.path.join(root_dir, "LICENSE")
    if os.path.exists(src_license):
        shutil.copy2(src_license, os.path.join(temp_pack_dir, "LICENSE"))
    
    # 6. README.txt
    readme_content = """====================================================================
  Excelギターシーケンサー (Excel Guitar Sequencer) Ver 1.0
====================================================================

【重要：初回起動時のブロック解除について】
インターネットからダウンロードしたファイルは、Windowsのセキュリティ機能により
マクロの実行がブロックされる場合があります。

起動できない・マクロが動かない場合は、以下の手順でブロックを解除してください：
1. ダウンロードした ZIP ファイル（または「Excelギターシーケンサー.xlsm」）を右クリックして [プロパティ] を開きます。
2. 全般タブの一番下にある「セキュリティ: 許可する（またはブロックの解除）」にチェックを入れます。
3. [OK] をクリックして閉じ、ファイルを再度開いてください。

--------------------------------------------------------------------
【使い方】
--------------------------------------------------------------------
1.「Excelギターシーケンサー.xlsm」を Excel で開きます（マクロを有効化してください）。
2. シート上でギターパターン（和音・単音）を打ち込みます。
   ・A列: ギター音階（E2〜E5 / 3オクターブのピアノロール）
   ・B列以降: 鳴らしたいタイミングのセルに「x」を入力（1マス＝16分音符、4マスで1拍）
     ※ 同一列に複数の「x」を打つと和音（コード）が鳴ります！
   ・A39セル: BPM（テンポ）を入力（例: 120）
   ・A41セル: 音色番号（例: 26=アコギ, 28=エレキクリーン, 31=ディストーション, 29=ミュート）

3. 用途に合わせてボタンをクリック！
   ・「🎵 直接再生 (Python不要)」:
       Python不要！Excelから直接スピーカーでギター音が鳴ります（停止は Esc キー）。
   ・「💾 MIDI出力 (DAW用)」:
       DAW用のMIDIファイル（generated_guitar_pattern.mid）を自動生成します。
       ※ MIDI出力機能のみ、事前に `pip install pretty_midi` が必要です。

詳しい設定変更や音色一覧は「Manual.txt」をご覧ください。
====================================================================
"""
    with open(os.path.join(temp_pack_dir, "README.txt"), "w", encoding="cp932", errors="replace") as f:
        f.write(readme_content)
        
    if os.path.exists(zip_filepath):
        os.remove(zip_filepath)
        
    with zipfile.ZipFile(zip_filepath, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for root, dirs, files in os.walk(temp_pack_dir):
            for file in files:
                file_path = os.path.join(root, file)
                arcname = os.path.relpath(file_path, release_dir)
                zipf.write(file_path, arcname)
                
    shutil.rmtree(temp_pack_dir)
    print(f"Successfully created release package: {zip_filepath}")

if __name__ == "__main__":
    create_release_zip()
