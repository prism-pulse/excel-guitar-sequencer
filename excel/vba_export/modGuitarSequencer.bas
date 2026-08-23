Attribute VB_Name = "modGuitarSequencer"
Option Explicit

'==================================================================================================
'                           Windows API 関数宣言 (64bit / 32bit 両対応)
'==================================================================================================
#If VBA7 Then
    ' --- MIDI 音声出力 API (winmm.dll) ---
    Private Declare PtrSafe Function midiOutOpen Lib "winmm.dll" ( _
        ByRef lphMidiOut As LongPtr, _
        ByVal uDeviceID As Long, _
        ByVal dwCallback As LongPtr, _
        ByVal dwInstance As LongPtr, _
        ByVal dwFlags As Long) As Long

    Private Declare PtrSafe Function midiOutShortMsg Lib "winmm.dll" ( _
        ByVal hMidiOut As LongPtr, _
        ByVal dwMsg As Long) As Long

    Private Declare PtrSafe Function midiOutClose Lib "winmm.dll" ( _
        ByVal hMidiOut As LongPtr) As Long

    ' --- 高精度タイマー & キー入力 API ---
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare PtrSafe Function timeBeginPeriod Lib "winmm.dll" (ByVal uPeriod As Long) As Long
    Private Declare PtrSafe Function timeEndPeriod Lib "winmm.dll" (ByVal uPeriod As Long) As Long
    Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#Else
    ' --- 32bit Office 用宣言 ---
    Private Declare Function midiOutOpen Lib "winmm.dll" ( _
        ByRef lphMidiOut As Long, _
        ByVal uDeviceID As Long, _
        ByVal dwCallback As Long, _
        ByVal dwInstance As Long, _
        ByVal dwFlags As Long) As Long

    Private Declare Function midiOutShortMsg Lib "winmm.dll" ( _
        ByVal hMidiOut As Long, _
        ByVal dwMsg As Long) As Long

    Private Declare Function midiOutClose Lib "winmm.dll" ( _
        ByVal hMidiOut As Long) As Long

    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare Function timeBeginPeriod Lib "winmm.dll" (ByVal uPeriod As Long) As Long
    Private Declare Function timeEndPeriod Lib "winmm.dll" (ByVal uPeriod As Long) As Long
    Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#End If


'==================================================================================================
'                                         定数定義
'==================================================================================================
Private Const SETTINGS_INI_FILE As String = "settings.ini" ' 外部設定ファイル名
Private Const MIDI_OUTPUT_FILE As String = "generated_guitar_pattern.mid" ' 生成されるMIDIファイル名
Private Const ON_MARKER As String = "x"                    ' 発音マーカー
Private Const MIDI_MAPPER As Long = -1                     ' デフォルト MIDI デバイス
Private Const VK_ESCAPE As Long = &H1B                     ' Esc キーコード


'==================================================================================================
'                                         公開マクロ
'==================================================================================================

''' <summary>
''' 【機能1】Excel単体で直接ギター（和音・単音）をプレビュー再生します（Python不要・黒い画面なし）。
''' </summary>
Public Sub PlayGuitarDirect()
    Dim ws As Worksheet
    Dim noteMap As Object
    Dim settings As Object
    Dim bpm As Double
    Dim programNum As Long
    Dim stepMs As Long
    Dim startCol As Long, endCol As Long
    Dim startRow As Long, endRow As Long
    Dim velocity As Long
    Dim stepIdx As Long, rowIdx As Long
    Dim noteName As String
    Dim noteNum As Long
    Dim midiMsg As Long
    Dim noteCount As Long
    
    Dim activeNotes() As Long
    Dim activeCount As Long
    Dim currentNotes() As Long
    Dim currentCount As Long
    Dim k As Long
    
    #If VBA7 Then
        Dim hMidi As LongPtr
    #Else
        Dim hMidi As Long
    #End If

    On Error GoTo CleanUp

    Set ws = ActiveSheet

    ' 1. ガード処理
    If ws.Name = "はじめに" Or ws.Name = "説明" Then
        MsgBox "「はじめに」は説明用シートです。" & vbCrLf & _
               "下のシートタブから「アコギアルペジオ」「ロックリフ」「ファンクカッティング」「ジャズコード」「新規作成」などを選択して再生してください。", _
               vbInformation, "シート選択のお願い"
        Exit Sub
    End If

    ' 2. 設定読み込み
    Set settings = LoadSettings(ThisWorkbook.Path & "\" & SETTINGS_INI_FILE)
    Set noteMap = CreateGuitarNoteMap()

    bpm = GetBpmFromSheet(ws, CStr(settings("BPM_Cell")), CDbl(settings("DefaultBPM")))
    programNum = GetProgramFromSheet(ws, CStr(settings("Program_Cell")), CLng(settings("DefaultProgram")))
    velocity = CLng(settings("Velocity"))
    startRow = CLng(settings("Data_Start_Row"))
    endRow = CLng(settings("Data_End_Row"))
    startCol = CLng(settings("Data_Start_Col"))
    
    endCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If endCol < startCol + 31 Then endCol = startCol + 31

    stepMs = CLng((60000# / bpm) / 4#)
    If stepMs < 10 Then stepMs = 10

    ' 3. 有効な打ち込みがあるか事前チェック
    noteCount = 0
    For rowIdx = startRow To endRow
        noteName = Trim(ws.Cells(rowIdx, 1).Value)
        If noteMap.Exists(noteName) Then
            For stepIdx = startCol To endCol
                If LCase(Trim(ws.Cells(rowIdx, stepIdx).Value)) = ON_MARKER Then
                    noteCount = noteCount + 1
                End If
            Next stepIdx
        End If
    Next rowIdx

    If noteCount = 0 Then
        MsgBox "ギターパターン（'x' の入力）がありません。" & vbCrLf & _
               "グリッドのセルに 'x' を入力してから再生してください。", vbExclamation, "入力確認"
        Exit Sub
    End If

    ' 4. Windows MIDI デバイスをオープン (Microsoft GS Wavetable Synth)
    If midiOutOpen(hMidi, MIDI_MAPPER, 0, 0, 0) <> 0 Then
        MsgBox "MIDI 出力デバイスを開けませんでした。", vbCritical, "エラー"
        Exit Sub
    End If

    ' プログラムチェンジ (音色切り替え: チャンネル1 = &HC0 + Program-1)
    Dim progIdx As Long
    progIdx = programNum - 1
    If progIdx < 0 Then progIdx = 0
    If progIdx > 127 Then progIdx = 127
    midiOutShortMsg hMidi, &HC0 Or (progIdx * &H100&)

    timeBeginPeriod 1
    Application.StatusBar = "🎵 ギター直接再生中... (BPM: " & bpm & ", 音色: GM " & programNum & ")  [Escキーで停止]"

    activeCount = 0
    ReDim activeNotes(0 To 64)

    ' 5. ステップ順次発音ループ (和音対応)
    For stepIdx = startCol To endCol
        If (GetAsyncKeyState(VK_ESCAPE) And &H8000) <> 0 Then
            Exit For
        End If

        currentCount = 0
        ReDim currentNotes(0 To 64)

        ' そのステップで鳴らす全音階（和音）を走査
        For rowIdx = startRow To endRow
            noteName = Trim(ws.Cells(rowIdx, 1).Value)
            If noteMap.Exists(noteName) Then
                If LCase(Trim(ws.Cells(rowIdx, stepIdx).Value)) = ON_MARKER Then
                    noteNum = noteMap(noteName)
                    currentNotes(currentCount) = noteNum
                    currentCount = currentCount + 1
                End If
            End If
        Next rowIdx

        ' 新しい音がある場合、前の和音をすべてノートオフして新しい和音をノートオン
        If currentCount > 0 Then
            For k = 0 To activeCount - 1
                midiOutShortMsg hMidi, &H80 Or (activeNotes(k) * &H100&)
            Next k

            For k = 0 To currentCount - 1
                midiMsg = &H90 Or (currentNotes(k) * &H100&) Or (velocity * &H10000)
                midiOutShortMsg hMidi, midiMsg
                activeNotes(k) = currentNotes(k)
            Next k
            activeCount = currentCount
        End If

        DoEvents
        Sleep stepMs
    Next stepIdx

    ' 演奏終了時の全ノートオフ
    For k = 0 To activeCount - 1
        midiOutShortMsg hMidi, &H80 Or (activeNotes(k) * &H100&)
    Next k

CleanUp:
    timeEndPeriod 1
    If hMidi <> 0 Then
        midiOutClose hMidi
        hMidi = 0
    End If
    Application.StatusBar = False
End Sub

''' <summary>
''' 【機能2】Python をバックグラウンドで呼び出して MIDI ファイルを生成・保存します (黒い画面なし)。
''' </summary>
Public Sub GenerateMIDIFile()
    Dim ws As Worksheet
    Dim settings As Object
    Dim noteMap As Object
    Dim bpm As Double
    Dim programNum As Long
    Dim secondsPerBeat As Double
    Dim wbPath As String
    Dim iniPath As String
    Dim pyExe As String
    Dim scriptPath As String
    Dim csvPath As String
    Dim midiPath As String
    Dim noteCount As Long
    Dim exitCode As Long

    On Error GoTo ErrorHandler

    Set ws = ActiveSheet

    If ws.Name = "はじめに" Or ws.Name = "説明" Then
        MsgBox "「はじめに」は説明用シートです。" & vbCrLf & _
               "下のシートタブから「アコギアルペジオ」「ロックリフ」「ファンクカッティング」「ジャズコード」「新規作成」などを選択してから実行してください。", _
               vbInformation, "シート選択のお願い"
        Exit Sub
    End If

    wbPath = ThisWorkbook.Path
    iniPath = wbPath & "\" & SETTINGS_INI_FILE
    midiPath = wbPath & "\" & MIDI_OUTPUT_FILE

    Set settings = LoadSettings(iniPath)
    Set noteMap = CreateGuitarNoteMap()

    pyExe = CStr(settings("PythonExe"))
    
    scriptPath = CStr(settings("PythonScript"))
    If InStr(scriptPath, ":") = 0 And Left(scriptPath, 2) <> "\\" Then
        scriptPath = wbPath & "\" & scriptPath
    End If
    
    csvPath = CStr(settings("OutputCSV"))
    If InStr(csvPath, ":") = 0 And Left(csvPath, 2) <> "\\" Then
        csvPath = wbPath & "\" & csvPath
    End If

    bpm = GetBpmFromSheet(ws, CStr(settings("BPM_Cell")), CDbl(settings("DefaultBPM")))
    programNum = GetProgramFromSheet(ws, CStr(settings("Program_Cell")), CLng(settings("DefaultProgram")))
    secondsPerBeat = 60# / bpm

    ' 1. CSVエクスポート (先頭にプログラム番号メタデータを付与)
    noteCount = ExportGuitarPatternToCSV( _
        ws, _
        csvPath, _
        noteMap, _
        secondsPerBeat, _
        programNum, _
        CLng(settings("Data_Start_Row")), _
        CLng(settings("Data_End_Row")), _
        CLng(settings("Data_Start_Col")), _
        CInt(settings("Velocity")))

    If noteCount = 0 Then
        MsgBox "有効なギターパターン（'x' の入力）が見つかりませんでした。" & vbCrLf & _
               "グリッドのセルに 'x' を入力してから実行してください。", vbExclamation, "入力確認"
        Exit Sub
    End If

    ' 2. バックグラウンドでPythonを実行 (黒い画面なし・同期実行)
    Application.StatusBar = "MIDIファイルを生成中..."
    exitCode = ExecutePythonScriptSilent(pyExe, scriptPath, csvPath, wbPath)
    Application.StatusBar = False

    ' 3. 完了通知
    If exitCode = 0 And Len(Dir(midiPath)) > 0 Then
        MsgBox "MIDIファイルを正常に生成しました！" & vbCrLf & vbCrLf & _
               "【ファイル名】 " & MIDI_OUTPUT_FILE & vbCrLf & _
               "【総ノート数】 " & noteCount & " ノート (BPM: " & bpm & ", 音色: GM " & programNum & ")" & vbCrLf & vbCrLf & _
               "DAWソフト等にドラッグ＆ドロップしてご利用いただけます。", vbInformation, "MIDI生成完了"
    Else
        MsgBox "MIDIファイルの生成に失敗しました。" & vbCrLf & _
               "Python環境 (pretty_midi) が正しくインストールされているか確認してください。", vbCritical, "エラー"
    End If

    Exit Sub

ErrorHandler:
    Application.StatusBar = False
    MsgBox "エラーが発生しました。" & vbCrLf & _
           "エラー番号: " & Err.Number & vbCrLf & _
           "エラー内容: " & Err.Description, vbCritical, "エラー"
End Sub

''' <summary>
''' 【機能3】アクティブシートのギターパターンを一括消去します。
''' </summary>
Public Sub ClearActivePattern()
    Dim ws As Worksheet
    Dim ans As VbMsgBoxResult
    
    Set ws = ActiveSheet
    
    If ws.Name = "はじめに" Or ws.Name = "説明" Then
        MsgBox "このシートは説明用シートのためクリア対象のパターンはありません。", vbInformation, "情報"
        Exit Sub
    End If
    
    ans = MsgBox("現在のシート「" & ws.Name & "」のギターパターンをすべて消去しますか？", _
                 vbYesNo + vbQuestion + vbDefaultButton2, "パターンクリアの確認")
    
    If ans = vbYes Then
        Application.ScreenUpdating = False
        ws.Range("B2:AG38").ClearContents
        Application.ScreenUpdating = True
        MsgBox "ギターパターンを消去しました。", vbInformation, "完了"
    End If
End Sub


'==================================================================================================
'                                     内部ヘルパー関数
'==================================================================================================

Private Function LoadSettings(ByVal iniPath As String) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    dict("PythonExe") = "python.exe"
    dict("PythonScript") = "generate_midi_from_excel_text.py"
    dict("OutputCSV") = "guitar_pattern_data.csv"
    dict("OutputMIDI") = "generated_guitar_pattern.mid"
    dict("DefaultBPM") = 120
    dict("DefaultProgram") = 26
    dict("Velocity") = 100
    dict("BPM_Cell") = "A39"
    dict("Program_Cell") = "A41"
    dict("Data_Start_Row") = 2
    dict("Data_End_Row") = 38
    dict("Data_Start_Col") = 2

    If Len(Dir(iniPath)) > 0 Then
        Dim fileNum As Integer
        Dim lineText As String
        Dim eqPos As Long
        Dim keyName As String
        Dim valStr As String

        fileNum = FreeFile
        Open iniPath For Input As #fileNum
        Do While Not EOF(fileNum)
            Line Input #fileNum, lineText
            lineText = Trim(lineText)
            If Len(lineText) > 0 And Left(lineText, 1) <> ";" And Left(lineText, 1) <> "#" And Left(lineText, 1) <> "[" Then
                eqPos = InStr(lineText, "=")
                If eqPos > 1 Then
                    keyName = Trim(Left(lineText, eqPos - 1))
                    valStr = Trim(Mid(lineText, eqPos + 1))
                    If InStr(valStr, ";") > 0 Then
                        valStr = Trim(Left(valStr, InStr(valStr, ";") - 1))
                    End If
                    dict(keyName) = valStr
                End If
            End If
        Loop
        Close #fileNum
    End If

    Set LoadSettings = dict
End Function

Private Function CreateGuitarNoteMap() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    ' 3オクターブ (E2〜E5: MIDIノート 40〜76) の音階マップ
    dict("E5 (ミ)") = 76
    dict("D#5 / Eb5") = 75
    dict("D5 (レ)") = 74
    dict("C#5 / Db5") = 73
    dict("C5 (ド)") = 72
    dict("B4 (シ)") = 71
    dict("A#4 / Bb4") = 70
    dict("A4 (ラ)") = 69
    dict("G#4 / Ab4") = 68
    dict("G4 (ソ)") = 67
    dict("F#4 / Gb4") = 66
    dict("F4 (ファ)") = 65
    dict("E4 (ミ)") = 64
    dict("D#4 / Eb4") = 63
    dict("D4 (レ)") = 62
    dict("C#4 / Db4") = 61
    dict("C4 (ド)") = 60
    dict("B3 (シ)") = 59
    dict("A#3 / Bb3") = 58
    dict("A3 (ラ)") = 57
    dict("G#3 / Ab3") = 56
    dict("G3 (ソ)") = 55
    dict("F#3 / Gb3") = 54
    dict("F3 (ファ)") = 53
    dict("E3 (ミ)") = 52
    dict("D#3 / Eb3") = 51
    dict("D3 (レ)") = 50
    dict("C#3 / Db3") = 49
    dict("C3 (ド)") = 48
    dict("B2 (シ)") = 47
    dict("A#2 / Bb2") = 46
    dict("A2 (ラ)") = 45
    dict("G#2 / Ab2") = 44
    dict("G2 (ソ)") = 43
    dict("F#2 / Gb2") = 42
    dict("F2 (ファ)") = 41
    dict("E2 (ミ)") = 40

    Set CreateGuitarNoteMap = dict
End Function

Private Function GetBpmFromSheet(ByVal ws As Worksheet, ByVal bpmCellAddress As String, ByVal defaultBpm As Double) As Double
    Dim bpm As Double
    On Error Resume Next
    bpm = CDbl(Trim(ws.Range(bpmCellAddress).Value))
    On Error GoTo 0

    If bpm <= 0 Then bpm = defaultBpm
    GetBpmFromSheet = bpm
End Function

Private Function GetProgramFromSheet(ByVal ws As Worksheet, ByVal progCellAddress As String, ByVal defaultProg As Long) As Long
    Dim prog As Long
    Dim valStr As String
    On Error Resume Next
    valStr = Trim(ws.Range(progCellAddress).Value)
    If InStr(valStr, " ") > 0 Then
        prog = CLng(Left(valStr, InStr(valStr, " ") - 1))
    Else
        prog = CLng(valStr)
    End If
    On Error GoTo 0

    If prog <= 0 Or prog > 128 Then prog = defaultProg
    GetProgramFromSheet = prog
End Function

Private Function ExportGuitarPatternToCSV(ByVal ws As Worksheet, ByVal csvPath As String, _
                                          ByVal noteMap As Object, ByVal secondsPerBeat As Double, _
                                          ByVal programNum As Long, _
                                          ByVal startRow As Long, ByVal endRow As Long, _
                                          ByVal startCol As Long, ByVal velocity As Integer) As Long
    Dim fileNum As Integer
    Dim i As Long, j As Long
    Dim noteName As String
    Dim beatValue As String
    Dim noteNumber As Integer
    Dim startTime As Double
    Dim duration As Double
    Dim lastCol As Long
    Dim count As Long

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastCol < startCol Then lastCol = startCol + 31

    duration = secondsPerBeat / 4# ' 16分音符長

    count = 0
    fileNum = FreeFile
    Open csvPath For Output As #fileNum

    Print #fileNum, "# PROGRAM: " & programNum

    For j = startCol To lastCol
        startTime = (j - startCol) * (secondsPerBeat / 4#)

        For i = startRow To endRow
            noteName = Trim(ws.Cells(i, 1).Value)

            If noteMap.Exists(noteName) Then
                noteNumber = noteMap(noteName)
                beatValue = Trim(ws.Cells(i, j).Value)

                If LCase(beatValue) = ON_MARKER Then
                    Print #fileNum, noteNumber & "," & velocity & "," & Format(startTime, "0.0000") & "," & Format(duration, "0.0000")
                    count = count + 1
                End If
            End If
        Next i
    Next j

    Close #fileNum
    ExportGuitarPatternToCSV = count
End Function

Private Function ExecutePythonScriptSilent(ByVal pythonExe As String, ByVal scriptPath As String, ByVal csvPath As String, ByVal workDir As String) As Long
    Dim wsh As Object
    Dim cmd As String
    Dim exitCode As Long

    On Error GoTo ErrorHandler

    Set wsh = CreateObject("WScript.Shell")
    cmd = "cmd.exe /c cd /d """ & workDir & """ && """ & pythonExe & """ """ & scriptPath & """ """ & csvPath & """"

    exitCode = wsh.Run(cmd, 0, True)
    ExecutePythonScriptSilent = exitCode
    Exit Function

ErrorHandler:
    ExecutePythonScriptSilent = -1
End Function
