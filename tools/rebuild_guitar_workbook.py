import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
import sys
import shutil
import win32com.client as win32

# ギター音階リスト (高い音 E5 から 低い音 E2 へ: 3オクターブ・37音階)
GUITAR_NOTES = [
    ("E5 (ミ)", 76, False),
    ("D#5 / Eb5", 75, True),
    ("D5 (レ)", 74, False),
    ("C#5 / Db5", 73, True),
    ("C5 (ド)", 72, False),
    ("B4 (シ)", 71, False),
    ("A#4 / Bb4", 70, True),
    ("A4 (ラ)", 69, False),
    ("G#4 / Ab4", 68, True),
    ("G4 (ソ)", 67, False),
    ("F#4 / Gb4", 66, True),
    ("F4 (ファ)", 65, False),
    ("E4 (ミ) [1弦]", 64, False),
    ("D#4 / Eb4", 63, True),
    ("D4 (レ)", 62, False),
    ("C#4 / Db4", 61, True),
    ("C4 (ド) [中央]", 60, False),
    ("B3 (シ) [2弦]", 59, False),
    ("A#3 / Bb3", 58, True),
    ("A3 (ラ)", 57, False),
    ("G#3 / Ab3", 56, True),
    ("G3 (ソ) [3弦]", 55, False),
    ("F#3 / Gb3", 54, True),
    ("F3 (ファ)", 53, False),
    ("E3 (ミ)", 52, False),
    ("D#3 / Eb3", 51, True),
    ("D3 (レ) [4弦]", 50, False),
    ("C#3 / Db3", 49, True),
    ("C3 (ド)", 48, False),
    ("B2 (シ)", 47, False),
    ("A#2 / Bb2", 46, True),
    ("A2 (ラ) [5弦]", 45, False),
    ("G#2 / Ab2", 44, True),
    ("G2 (ソ)", 43, False),
    ("F#2 / Gb2", 42, True),
    ("F2 (ファ)", 41, False),
    ("E2 (ミ) [6弦]", 40, False),
]

def style_sequencer_sheet(ws, title, bpm_value, program_value, pattern_dict=None):
    font_header_a1 = Font(name="Yu Gothic", size=10, bold=True, color="FFFFFF")
    font_header_beat = Font(name="Yu Gothic", size=9, bold=True, color="FFFFFF")
    
    font_white_key = Font(name="Yu Gothic", size=9, bold=True, color="1E293B")
    font_black_key = Font(name="Yu Gothic", size=9, bold=True, color="F8FAFC")
    
    font_marker = Font(name="Segoe UI", size=11, bold=True, color="1E3A8A")
    font_lbl = Font(name="Yu Gothic", size=9, bold=True, color="475569")
    font_val = Font(name="Segoe UI", size=11, bold=True, color="1E3A8A")
    
    fill_header_bar1 = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_header_bar2 = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    
    fill_white_key = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_black_key = PatternFill(start_color="334155", end_color="334155", fill_type="solid")
    
    fill_grid_white_a = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_grid_white_b = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_grid_black_a = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_grid_black_b = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    
    fill_control_lbl = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    fill_control_val = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    
    thin_gray = Side(style="thin", color="CBD5E1")
    thick_dark = Side(style="medium", color="475569")
    double_bottom = Side(style="double", color="1E3A8A")
    
    border_cell = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    border_inst = Border(left=thin_gray, right=thick_dark, top=thin_gray, bottom=thin_gray)
    
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center", indent=1)
    
    ws.row_dimensions[1].height = 24
    for r in range(2, 39):
        ws.row_dimensions[r].height = 17
    ws.row_dimensions[39].height = 18
    ws.row_dimensions[40].height = 22
    ws.row_dimensions[41].height = 18
    ws.row_dimensions[42].height = 22

    ws.column_dimensions['A'].width = 24
    for step in range(1, 33):
        col_letter = get_column_letter(step + 1)
        ws.column_dimensions[col_letter].width = 4.2

    # A1
    ws.cell(1, 1, value="ギター音階 (ピアノロール)")
    ws.cell(1, 1).font = font_header_a1
    ws.cell(1, 1).fill = fill_header_bar1
    ws.cell(1, 1).alignment = align_center
    ws.cell(1, 1).border = border_cell

    # 1行目
    for step in range(1, 33):
        c = step + 1
        cell = ws.cell(1, c)
        bar = (step - 1) // 16 + 1
        beat = ((step - 1) % 16) // 4 + 1
        sub = ((step - 1) % 4) + 1
        
        if sub == 1:
            cell.value = f"{beat}拍"
        else:
            cell.value = ""
            
        cell.font = font_header_beat
        cell.fill = fill_header_bar1 if bar == 1 else fill_header_bar2
        cell.alignment = align_center
        
        if step == 16:
            cell.border = Border(left=thin_gray, right=thick_dark, top=thin_gray, bottom=double_bottom)
        else:
            cell.border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=double_bottom)

    # 音階行 & グリッド
    for idx, (note_name, _, is_black) in enumerate(GUITAR_NOTES):
        r = idx + 2
        cell_a = ws.cell(r, 1, value=note_name)
        cell_a.font = font_black_key if is_black else font_white_key
        cell_a.fill = fill_black_key if is_black else fill_white_key
        cell_a.alignment = align_left
        cell_a.border = border_inst
        
        for step in range(1, 33):
            c = step + 1
            cell = ws.cell(r, c)
            
            beat_idx = (step - 1) // 4
            if is_black:
                cell.fill = fill_grid_black_a if (beat_idx % 2 == 0) else fill_grid_black_b
            else:
                cell.fill = fill_grid_white_a if (beat_idx % 2 == 0) else fill_grid_white_b
                
            cell.font = font_marker
            cell.alignment = align_center
            
            if step == 16:
                cell.border = Border(left=thin_gray, right=thick_dark, top=thin_gray, bottom=thin_gray)
            else:
                cell.border = border_cell
                
            if pattern_dict and note_name in pattern_dict:
                if step in pattern_dict[note_name]:
                    cell.value = "x"
                else:
                    cell.value = None
            else:
                cell.value = None

    # コントロール行 (BPM & 音色)
    ws.cell(39, 1, value="BPM (テンポ)")
    ws.cell(39, 1).font = font_lbl
    ws.cell(39, 1).alignment = align_center
    ws.cell(39, 1).fill = fill_control_lbl
    ws.cell(39, 1).border = Border(left=thin_gray, right=thick_dark, top=thin_gray, bottom=thin_gray)
    
    ws.cell(40, 1, value=bpm_value)
    ws.cell(40, 1).font = font_val
    ws.cell(40, 1).alignment = align_center
    ws.cell(40, 1).fill = fill_control_val
    ws.cell(40, 1).border = Border(left=thin_gray, right=thick_dark, top=thin_gray, bottom=thin_gray)

    ws.cell(41, 1, value="音色 (GM番号)")
    ws.cell(41, 1).font = font_lbl
    ws.cell(41, 1).alignment = align_center
    ws.cell(41, 1).fill = fill_control_lbl
    ws.cell(41, 1).border = Border(left=thin_gray, right=thick_dark, top=thin_gray, bottom=thin_gray)
    
    ws.cell(42, 1, value=program_value)
    ws.cell(42, 1).font = font_val
    ws.cell(42, 1).alignment = align_center
    ws.cell(42, 1).fill = fill_control_val
    ws.cell(42, 1).border = Border(left=thin_gray, right=thick_dark, top=thin_gray, bottom=thin_gray)

def style_info_sheet(ws):
    font_title = Font(name="Yu Gothic", size=16, bold=True, color="1E3A8A")
    font_section = Font(name="Yu Gothic", size=12, bold=True, color="FFFFFF")
    font_bold = Font(name="Yu Gothic", size=10, bold=True, color="1A202C")
    font_regular = Font(name="Yu Gothic", size=10, color="2D3748")
    font_mono = Font(name="Consolas", size=10, color="1E3A8A")
    
    fill_section = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_sub = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    
    thin_gray = Side(style="thin", color="CBD5E1")
    border_box = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    align_left = Alignment(horizontal="left", vertical="center")

    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 28
    ws.column_dimensions['C'].width = 26
    ws.column_dimensions['D'].width = 80

    ws.row_dimensions[2].height = 34
    
    ws.cell(2, 2, value="🎸 Excelギターシーケンサー 使い方ガイド")
    ws.cell(2, 2).font = font_title
    
    sections = [
        (4, "1. クイックスタート手順", [
            ("ステップ 1", "マクロの有効化", "ブックを開いた際に黄色のバーで表示される「コンテンツの有効化」をクリックします。"),
            ("ステップ 2", "パターンの選択", "下のシートタブから「アコギアルペジオ」「ロックリフ」「ファンクカッティング」「ジャズコード」「新規作成」を選択します。"),
            ("ステップ 3", "パターンの編集", "鳴らしたい音階とタイミングのセルに「x」を入力（同じ列に複数打つと和音・コードになります！）。"),
            ("ステップ 4", "BPM・音色の調整", "A40セルでテンポ(例: 120)、A42セルで音色番号(例: 26=アコギ, 28=エレキクリーン, 31=ディストーション)を設定。"),
            ("ステップ 5", "🎵 Excel直接再生", "「🎵 直接再生 (Python不要)」ボタンを押すと、Excelから直接ギター音が鳴ります！ [Escキーで停止]"),
            ("ステップ 6", "💾 MIDIファイル出力", "「💾 MIDI出力 (DAW用)」ボタンを押すと、DAW用のMIDIファイル (.mid) を生成できます。"),
        ]),
        (13, "2. GM標準ギター音色一覧 (A42セルで変更可能)", [
            ("GM 26", "Acoustic Guitar (steel)", "アコースティックギター（フォークギター）。澄んだ響きのアルペジオやコードストロークに最適。"),
            ("GM 25", "Acoustic Guitar (nylon)", "クラシックギター（ガットギター）。ボサノヴァ、クラシック、哀愁あるメロディ向け。"),
            ("GM 28", "Electric Guitar (clean)", "エレキギター（クリーン）。ポップス、ファンク、アルペジオなど透明感あるサウンド。"),
            ("GM 30", "Overdriven Guitar", "オーバードライブギター。心地よく歪んだロック・ブルースのバッキングやソロ。"),
            ("GM 31", "Distortion Guitar", "ディストーションギター。激しく歪んだハードロック・メタル・ヘヴィリフに最適。"),
            ("GM 29", "Electric Guitar (muted)", "ミュートギター。右手で弦を押さえてポコポコ刻むファンク・ディスコのカッティングに。"),
            ("GM 27", "Electric Guitar (jazz)", "ジャズギター（フルアコ）。丸く温かみのあるメロウなコードバッキング。"),
            ("GM 32", "Guitar Harmonics", "ギターハーモニクス（倍音奏法）。ベルのような美しいアクセント音。"),
        ]),
        (24, "3. 動作環境・システム仕様", [
            ("直接再生モード", "Windows 標準機能", "追加インストール一切不要で即座に動作します（Windows 10 / 11 対応）。"),
            ("MIDI出力モード", "Python 連携 (pretty_midi)", "DAW用MIDI書き出し時に pretty_midi を使用します。"),
            ("和音対応", "ポリフォニック発音", "同一タイミングに複数の音を同時に発音（コードストローク対応）。"),
        ])
    ]

    for start_row, sec_title, items in sections:
        ws.row_dimensions[start_row].height = 26
        ws.cell(start_row, 2, value=sec_title)
        ws.cell(start_row, 2).font = font_section
        ws.cell(start_row, 2).fill = fill_section
        ws.cell(start_row, 2).alignment = align_left
        
        for offset, row_data in enumerate(items):
            curr_r = start_row + 1 + offset
            ws.row_dimensions[curr_r].height = 22
            ws.cell(curr_r, 2, value=row_data[0]).font = font_bold
            ws.cell(curr_r, 2).fill = fill_sub
            ws.cell(curr_r, 2).border = border_box
            
            ws.cell(curr_r, 3, value=row_data[1]).font = font_mono
            ws.cell(curr_r, 3).border = border_box
            
            ws.cell(curr_r, 4, value=row_data[2]).font = font_regular
            ws.cell(curr_r, 4).border = border_box

def rebuild_all():
    root = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    temp_xlsx_path = os.path.join(root, "temp_guitar.xlsx")
    target_wb_name = "Excelギターシーケンサー.xlsm"
    target_wb_path = os.path.join(root, target_wb_name)
    excel_dir_wb_path = os.path.join(root, "excel", target_wb_name)

    print("Creating fresh workbook...")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    sheet_names = ["はじめに", "アコギアルペジオ", "ロックリフ", "ファンクカッティング", "ジャズコード", "新規作成"]
    for name in sheet_names:
        wb.create_sheet(title=name)

    print("Styling sheets...")
    style_info_sheet(wb["はじめに"])

    # 1. アコギアルペジオ (C -> G -> Am -> F の美しいアルペジオ / GM 26 / BPM 110)
    pat_arpeggio = {
        "C3 (ド)": [1], "E3 (ミ)": [2, 18], "G3 (ソ) [3弦]": [3, 11, 19, 27], "C4 (ド) [中央]": [4, 20],
        "G2 (ソ)": [9], "B2 (シ)": [10], "D3 (レ) [4弦]": [12],
        "A2 (ラ) [5弦]": [17], "C4 (ド) [中央]": [20],
        "F2 (ファ)": [25], "A2 (ラ) [5弦]": [26], "C3 (ド)": [28],
    }
    style_sequencer_sheet(wb["アコギアルペジオ"], "アコギアルペジオ", 110, 26, pat_arpeggio)

    # 2. ロックリフ (E5 -> G5 -> A5 パワーコード / GM 31 / BPM 130)
    pat_rock = {
        "E2 (ミ) [6弦]": [1, 3, 5, 17, 19, 21],
        "B2 (シ)": [1, 3, 5, 17, 19, 21],
        "G2 (ソ)": [7, 23],
        "D3 (レ) [4弦]": [7, 23],
        "A2 (ラ) [5弦]": [9, 13, 25, 29],
        "E3 (ミ)": [9, 13, 25, 29],
    }
    style_sequencer_sheet(wb["ロックリフ"], "ロックリフ", 130, 31, pat_rock)

    # 3. ファンクカッティング (E9コード 16分刻み / GM 29 / BPM 115)
    pat_funk = {
        "G#3 / Ab3": [1, 3, 4, 7, 9, 11, 12, 15, 17, 19, 20, 23, 25, 27, 28, 31],
        "D4 (レ)": [1, 3, 4, 7, 9, 11, 12, 15, 17, 19, 20, 23, 25, 27, 28, 31],
        "F#4 / Gb4": [1, 3, 4, 7, 9, 11, 12, 15, 17, 19, 20, 23, 25, 27, 28, 31],
    }
    style_sequencer_sheet(wb["ファンクカッティング"], "ファンクカッティング", 115, 29, pat_funk)

    # 4. ジャズコード (Dm7 -> G7 -> Cmaj7 / GM 27 / BPM 100)
    pat_jazz = {
        # Dm7 (1拍目 & 3拍裏)
        "D3 (レ) [4弦]": [1, 7], "F3 (ファ)": [1, 7], "A3 (ラ)": [1, 7], "C4 (ド) [中央]": [1, 7],
        # G7 (9拍目 & 11拍裏)
        "G2 (ソ)": [9, 15], "B2 (シ)": [9, 15], "F3 (ファ)": [9, 15], "B3 (シ) [2弦]": [9, 15],
        # Cmaj7 (17拍目 & 19拍裏)
        "C3 (ド)": [17, 23], "E3 (ミ)": [17, 23], "G3 (ソ) [3弦]": [17, 23], "B3 (シ) [2弦]": [17, 23],
    }
    style_sequencer_sheet(wb["ジャズコード"], "ジャズコード", 100, 27, pat_jazz)

    # 5. 新規作成
    style_sequencer_sheet(wb["新規作成"], "新規作成", 120, 26, None)

    wb.save(temp_xlsx_path)

    # Excel COM で開き、xlsm として保存して VBA と ボタンを注入
    print("Injecting VBA and buttons via COM...")
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        app_wb = excel.Workbooks.Open(temp_xlsx_path)
        app_wb.SaveAs(target_wb_path, FileFormat=52) # xlOpenXMLWorkbookMacroEnabled (.xlsm)

        vba_mod_path = os.path.join(root, "excel", "vba_export", "modGuitarSequencer.bas")
        with open(vba_mod_path, "r", encoding="utf-8", errors="ignore") as fp:
            vba_lines = [l for l in fp.readlines() if not l.strip().startswith("Attribute ")]
        clean_vba = "".join(vba_lines).strip()

        vb_proj = app_wb.VBProject
        new_c = vb_proj.VBComponents.Add(1)
        new_c.Name = "modGuitarSequencer"
        new_c.CodeModule.AddFromString(clean_vba)

        # 5つのシーケンサーシートにボタンを配置 (行39:42)
        for idx in range(2, 7):
            ws_com = app_wb.Worksheets(idx)
            sname = ws_com.Name
            
            for shp in list(ws_com.Shapes):
                if "Button" in shp.Name or "Btn" in shp.Name:
                    shp.Delete()

            # 1. 「🎵 直接再生 (Python不要)」ボタン (B39:F42)
            rng_direct = ws_com.Range("B39:F42")
            btn_direct = ws_com.Buttons().Add(rng_direct.Left + 2, rng_direct.Top + 2, rng_direct.Width - 4, rng_direct.Height - 4)
            btn_direct.Caption = "🎵 直接再生 (Python不要)"
            btn_direct.OnAction = "PlayGuitarDirect"
            btn_direct.Font.Bold = True
            btn_direct.Font.Size = 11
            btn_direct.Font.Name = "Yu Gothic"
            
            # 2. 「💾 MIDI出力 (DAW用)」ボタン (H39:K42)
            rng_midi = ws_com.Range("H39:K42")
            btn_midi = ws_com.Buttons().Add(rng_midi.Left + 2, rng_midi.Top + 2, rng_midi.Width - 4, rng_midi.Height - 4)
            btn_midi.Caption = "💾 MIDI出力 (DAW用)"
            btn_midi.OnAction = "GenerateMIDIFile"
            btn_midi.Font.Bold = True
            btn_midi.Font.Size = 10
            btn_midi.Font.Name = "Yu Gothic"

            # 3. 「🗑️ クリア」ボタン (M39:N42)
            rng_clear = ws_com.Range("M39:N42")
            btn_clear = ws_com.Buttons().Add(rng_clear.Left + 2, rng_clear.Top + 2, rng_clear.Width - 4, rng_clear.Height - 4)
            btn_clear.Caption = "🗑️ クリア"
            btn_clear.OnAction = "ClearActivePattern"
            btn_clear.Font.Bold = True
            btn_clear.Font.Size = 10
            btn_clear.Font.Name = "Yu Gothic"
            
            print(f"Added 3 action buttons to [{sname}].")

        # 個人情報クリーンアップ
        target_props = ["Author", "Last author", "Company", "Manager", "Title", "Subject", "Category", "Keywords", "Comments"]
        for p_name in target_props:
            try:
                app_wb.BuiltinDocumentProperties(p_name).Value = ""
            except:
                pass
        try:
            app_wb.RemovePersonalInformation = True
        except:
            pass
        try:
            app_wb.RemoveDocumentInformation(99)
        except:
            pass

        app_wb.Worksheets(1).Activate()
        app_wb.Save()
        app_wb.Close(False)
        print(f"Finalized and saved {target_wb_path}")
    finally:
        excel.Quit()
        if os.path.exists(temp_xlsx_path):
            os.remove(temp_xlsx_path)

    os.makedirs(os.path.dirname(excel_dir_wb_path), exist_ok=True)
    shutil.copy2(target_wb_path, excel_dir_wb_path)
    print(f"Copied to {excel_dir_wb_path}")

if __name__ == "__main__":
    rebuild_all()
