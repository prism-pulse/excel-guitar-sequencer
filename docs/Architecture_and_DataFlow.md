# 🎸 Excelギターシーケンサー - データフロー & 処理概要

本ドキュメントは、「Excelギターシーケンサー」のシステム構造、データフロー、2つの再生モード（Excel直接再生 / Python MIDI出力）の詳細を視覚的・構造的にまとめた設計解説資料です。

---

## 🗺️ 1. 全体アーキテクチャ概要 (両対応ハイブリッド設計)

本システムは、**「① Excel単体での直接ギター音（和音・単音）再生（Python不要）」** と **「② DAW連携用MIDIファイル出力（Python連携）」** の2つの独立した再生パイプラインを備えています。

```mermaid
graph TD
    classDef excel fill:#E8F0FE,stroke:#1E3A8A,stroke-width:2px,color:#1E3A8A;
    classDef vba fill:#DBEAFE,stroke:#2563EB,stroke-width:2px,color:#1E40AF;
    classDef file fill:#FEF3C7,stroke:#D97706,stroke-width:2px,color:#92400E;
    classDef python fill:#DCFCE7,stroke:#16A34A,stroke-width:2px,color:#166534;
    classDef output fill:#F3E8FF,stroke:#9333EA,stroke-width:2px,color:#6B21A8;

    subgraph UserLayer ["👤 ユーザー操作層 (GUI)"]
        UI["Excel パターンシート (アコギ / ロック / カッティング / ジャズ)<br>・ピアノロール音階 (E2〜E5) に 'x' を入力（複数で和音）<br>・BPM & 音色プログラム (GM 25〜32) 設定"]:::excel
        BTN_DIRECT["🔘 [ 🎵 直接再生 (Python不要) ]"]:::excel
        BTN_MIDI["🔘 [ 💾 MIDI出力 (DAW用) ]"]:::excel
    end

    subgraph ModeDirect ["【モード1: Excel直接再生】(Python完全不要)"]
        VBA_DIRECT["modGuitarSequencer.PlayGuitarDirect<br>・プログラムチェンジ (音色切替)<br>・和音（複数音）の同時ノートオン<br>・Escキー監視 (GetAsyncKeyState)"]:::vba
        WINMM["Windows MIDI API (winmm.dll)<br>Microsoft GS Wavetable Synth (Ch1)"]:::vba
        SOUND1["🔊 PCスピーカー / ヘッドフォン<br>(リアルタイム直接ギター和音発音)"]:::output
    end

    subgraph ModeMIDI ["【モード2: DAW連携用 MIDI出力】"]
        VBA_MIDI["modGuitarSequencer.GenerateMIDIFile<br>・打点 ('x') と和音をCSV出力<br>・Pythonプロセスを非表示同期実行"]:::vba
        CSV["📄 guitar_pattern_data.csv"]:::file
        PY_ENGINE["🐍 generate_midi_from_excel_text.py<br>・PrettyMIDI によるポリフォニックトラック構築"]:::python
        MID_FILE["🎵 generated_guitar_pattern.mid"]:::file
        DAW["🎹 各種DAWソフト (Cubase, Studio One 等)"]:::output
    end

    UI --> BTN_DIRECT
    UI --> BTN_MIDI

    BTN_DIRECT --> VBA_DIRECT
    VBA_DIRECT --> WINMM
    WINMM --> SOUND1

    BTN_MIDI --> VBA_MIDI
    VBA_MIDI --> CSV
    CSV --> PY_ENGINE
    PY_ENGINE --> MID_FILE
    MID_FILE -.->|ドラッグ＆ドロップ| DAW
```

---

## 🔄 2. 処理シーケンスの比較

### モード 1: 【Excel直接再生】(和音・単音両対応)
```mermaid
sequenceDiagram
    autonumber
    actor User as 👤 ユーザー
    participant Sheet as 📊 Excelシート
    participant VBA as ⚙️ VBA (PlayGuitarDirect)
    participant WinMM as 🎹 Windows MIDI (winmm.dll)
    participant Sound as 🔊 PCスピーカー

    User->>Sheet: [ 🎵 直接再生 (Python不要) ] をクリック
    Sheet->>VBA: PlayGuitarDirect() 呼び出し
    VBA->>WinMM: midiOutOpen() (MIDIデバイス初期化)
    VBA->>WinMM: midiOutShortMsg(プログラムチェンジ: 指定ギター音色)
    
    loop 全32ステップ (2小節)
        VBA->>Sheet: 列 j の 'x'（複数音階）を走査
        VBA->>WinMM: 前ステップの音をノートオフ
        VBA->>WinMM: 当ステップの全音（和音）をノートオン
        WinMM->>Sound: ギター和音を出力 🎸
        VBA->>VBA: Sleep(1ステップミリ秒) & Escキー判定
    end

    VBA->>WinMM: midiOutClose() (デバイス解放)
    VBA-->>User: 演奏完了
```

---

## 📊 3. 2つの再生モードの特徴比較

| 項目 | 🎵 直接再生モード | 💾 MIDI出力モード |
| :--- | :--- | :--- |
| **起動ボタン** | **`[ 🎵 直接再生 (Python不要) ]`** | **`[ 💾 MIDI出力 (DAW用) ]`** |
| **Python環境** | **不要（未インストールのPCでも即動作）** | 必要 (`pretty_midi` のみ) |
| **黒い画面** | **出ない（完全バックグラウンド）** | 出ない（非表示実行 ＋ MsgBox通知） |
| **主な用途** | ・手軽なコード進行・アルペジオの試聴<br>・Python環境がない人への配布<br>・即座のプレビュー | ・本格的な楽曲制作<br>・DAW（Cubase, FL Studio等）へのMIDI取り込み |
| **中断方法** | `Esc` キーを押すといつでも即時停止 | 自動完了 |
