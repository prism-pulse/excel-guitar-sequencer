#!/usr/bin/env python3
"""
generate_midi_from_excel_text.py

Excel ギターシーケンサーから出力された CSV データを読み込み、
PrettyMIDI を使用して GM 準拠のギター MIDI ファイル (generated_guitar_pattern.mid)
を高速に生成・保存する専用ツールです。
※ 和音（コード）および単音メロディの両方に対応しています。
"""

import os
import sys
import csv
from dataclasses import dataclass
from typing import List

try:
    import pretty_midi
except ImportError:
    print("[エラー] pretty_midi がインストールされていません。")
    print("        pip install pretty_midi を実行してください。")
    sys.exit(1)


# =================================================================================================
#                                           データモデル
# =================================================================================================

@dataclass
class GuitarNote:
    """ギターの 1 ノート発音イベントを表すデータクラス。"""
    pitch: int          # MIDI ノート番号 (例: 40=E2, 64=E4, 76=E5)
    velocity: int       # 発音の強さ・音量 (1 - 127)
    start_time: float   # 発音開始時刻 (秒)
    duration: float = 0.30  # 音の持続時間


# =================================================================================================
#                                         CSV パーサー
# =================================================================================================

class GuitarPatternCSVParser:
    """Excel から出力された中間 CSV ファイルを解析するクラス。"""

    @staticmethod
    def parse_file(csv_path: str):
        if not os.path.exists(csv_path):
            raise FileNotFoundError(f"CSV ファイルが見つかりません: {csv_path}")

        notes: List[GuitarNote] = []
        program = 26  # デフォルト: Acoustic Guitar (steel)

        with open(csv_path, mode="r", encoding="utf-8-sig", errors="replace", newline="") as fp:
            reader = csv.reader(fp)
            for row in reader:
                if not row:
                    continue

                if row[0].startswith("#"):
                    header_line = row[0].upper()
                    if "PROGRAM" in header_line:
                        try:
                            parts = header_line.split(":")
                            if len(parts) >= 2:
                                program = int(parts[1].strip())
                        except ValueError:
                            pass
                    continue

                if len(row) < 3:
                    continue

                try:
                    pitch = int(row[0].strip())
                    velocity = int(row[1].strip())
                    start_time = float(row[2].strip())
                    duration = float(row[3].strip()) if len(row) >= 4 else 0.30

                    pitch = max(0, min(127, pitch))
                    velocity = max(1, min(127, velocity))
                    start_time = max(0.0, start_time)
                    duration = max(0.05, duration)

                    notes.append(GuitarNote(pitch=pitch, velocity=velocity, start_time=start_time, duration=duration))
                except ValueError:
                    continue

        return notes, program


# =================================================================================================
#                                         MIDI 生成エンジン
# =================================================================================================

class MidiGuitarBuilder:
    """ギターノートリストから MIDI ファイルを構築するビルダー。"""

    DEFAULT_RESOLUTION = 4800

    @classmethod
    def build_and_save(cls, notes: List[GuitarNote], program: int, output_midi_path: str) -> bool:
        if not notes:
            return False

        midi = pretty_midi.PrettyMIDI(resolution=cls.DEFAULT_RESOLUTION)
        # GM音源ギター楽器トラック (is_drum=False)
        # 0-indexed にするため program - 1
        program_idx = max(0, min(127, program - 1))
        guitar_inst = pretty_midi.Instrument(
            program=program_idx,
            is_drum=False,
            name="Guitar"
        )

        for n in notes:
            midi_note = pretty_midi.Note(
                velocity=n.velocity,
                pitch=n.pitch,
                start=n.start_time,
                end=n.start_time + n.duration
            )
            guitar_inst.notes.append(midi_note)

        midi.instruments.append(guitar_inst)
        midi.write(output_midi_path)
        return True


# =================================================================================================
#                                           メイン処理
# =================================================================================================

def main() -> None:
    if len(sys.argv) < 2:
        print("使い方: python generate_midi_from_excel_text.py <guitar_pattern.csv>")
        sys.exit(1)

    csv_path = os.path.abspath(sys.argv[1])
    work_dir = os.path.dirname(csv_path)
    midi_output_path = os.path.join(work_dir, "generated_guitar_pattern.mid")

    try:
        notes, program = GuitarPatternCSVParser.parse_file(csv_path)
    except Exception as e:
        print(f"[エラー] CSV 読み込み失敗: {e}")
        sys.exit(1)

    if not notes:
        print("[警告] 有効なギターノートがありません。")
        sys.exit(0)

    success = MidiGuitarBuilder.build_and_save(notes, program, midi_output_path)
    if success:
        total_duration = max(n.start_time + n.duration for n in notes)
        print(f"[成功] MIDI生成完了: {midi_output_path} ({len(notes)} ノート, 音色: GM {program}, {total_duration:.2f}秒)")
        sys.exit(0)
    else:
        print("[エラー] MIDI ファイルの生成に失敗しました。")
        sys.exit(1)


if __name__ == "__main__":
    main()
