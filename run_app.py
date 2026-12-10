"""
配管長略図生成ツールのデスクトップ起動用ランチャー。

デスクトップのショートカット（または起動用batファイル）から呼び出されることを想定している。

処理の流れ:
  1. ファイル選択ダイアログで使用するExcel（.xlsm/.xlsx）を選ぶ
     （前回選んだファイルを次回の初期値として記憶する）
  2. 施工日付を番号で選ぶ（入力を間違えても終了せず、何度でも選び直せる）
  3. 選んだExcelと日付を環境変数で main.py に渡し、同一プロセスで実行する
  4. 生成されたDXFをJWCADで自動的に開く（JWCADが見つからなければ保存先フォルダを開く）
  5. 生成後は 2. の日付選択画面に戻る。終わるときは日付選択画面で 0 を入力する

`python main.py` を直接実行する従来の使い方には一切影響しない
（環境変数が無い場合、main.py は従来通り constants.EXCEL_FILE_NAME と対話入力を使う）。
"""

import os
import sys
import json
import runpy
import traceback
import subprocess
import tkinter as tk
from tkinter import filedialog

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

import constants as ct  # sys.pathの設定後にimportする
import components as cn

MAIN_PY_PATH = os.path.join(PROJECT_DIR, "main.py")
LAST_SELECTION_PATH = os.path.join(PROJECT_DIR, ".last_excel.json")
DEFAULT_SAMPLE_EXCEL = os.path.join(PROJECT_DIR, "data", "配管長略図.xlsm")

# 日付選択画面で終了するときの入力（0 が基本。打ち間違い対策に別表記も受け付ける）
QUIT_WORDS = {"0", "q", "quit", "exit", "終了"}

LINE = "=" * 56


def load_last_excel_path():
    """前回選択したExcelパスを読み込む（無い・壊れている場合は None）。"""
    try:
        with open(LAST_SELECTION_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        path = data.get("last_excel_path")
        if path and os.path.exists(path):
            return path
    except (OSError, ValueError):
        pass
    return None


def save_last_excel_path(path):
    """次回起動時の初期値として選択したExcelパスを記憶する。失敗しても起動自体は継続する。"""
    try:
        with open(LAST_SELECTION_PATH, "w", encoding="utf-8") as f:
            json.dump({"last_excel_path": path}, f, ensure_ascii=False, indent=2)
    except OSError as e:
        print(f"[警告] 前回選択の記憶に失敗しました（次回も再選択してください）: {e}")


def determine_initial_path():
    """ダイアログの初期表示パスを決める。優先順: 前回選択 → constants.EXCEL_FILE_NAME → 同梱サンプル。"""
    for candidate in (load_last_excel_path(), ct.EXCEL_FILE_NAME, DEFAULT_SAMPLE_EXCEL):
        if candidate and os.path.exists(candidate):
            return candidate
    return None


def ask_excel_path():
    """ファイル選択ダイアログを表示し、選択されたパスを返す（キャンセル時はNone）。"""
    initial_path = determine_initial_path()
    initial_dir = os.path.dirname(initial_path) if initial_path else PROJECT_DIR
    initial_file = os.path.basename(initial_path) if initial_path else ""

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        selected = filedialog.askopenfilename(
            parent=root,
            title="配管長略図生成 - 使用するExcelファイルを選択してください",
            initialdir=initial_dir,
            initialfile=initial_file,
            filetypes=[("Excelファイル", "*.xlsm *.xlsx"), ("すべてのファイル", "*.*")],
        )
    finally:
        root.destroy()
    return selected or None


def load_available_dates(excel_path):
    """Excelから施工日付の一覧を取得する（main.py内で使われるのと同じ並び・同じ表記）。"""
    return cn.get_available_dates(cn.excel_to_dict(excel_path))


def ask_target_date(dates):
    """施工日付を選ばせる。入力を間違えても終了せず聞き直す。終了が選ばれたら None を返す。"""
    print()
    print(LINE)
    print(" 施工日付を選んでください")
    print(LINE)
    for i, date in enumerate(dates, 1):
        print(f"  {i:>2}. {date}")
    print()
    print("   0. 終了する")

    while True:
        try:
            answer = input(f"\n番号(1〜{len(dates)}) または日付を入力してEnter: ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n終了します。")
            return None

        if answer.lower() in QUIT_WORDS:
            return None

        if not answer:
            print(f"[!] 何も入力されていません。番号(1〜{len(dates)})か日付、終わるなら 0 を入力してください。")
            continue

        if answer.isdigit():
            index = int(answer)
            if 1 <= index <= len(dates):
                return dates[index - 1]
            print(f"[!] 番号は 1〜{len(dates)} の範囲で入力してください（終わるなら 0）。")
            continue

        if answer in dates:
            return answer

        print(f"[!]「{answer}」は一覧にありません。番号で選ぶのが確実です。もう一度どうぞ。")


def print_error_hints():
    """エラー時によくある原因を案内する。"""
    print("\nよくある原因:")
    print(" ・Excelファイルを開いたままになっていないか（閉じてから選び直してください）")
    print(" ・Excelの名称欄に、まだ対応していない材料名が入っていないか")
    print(" ・選択したファイルが配管長略図の決まった形式のExcel（.xlsm/.xlsx）か")


def open_result(dxf_path):
    """生成したDXFをJWCADで開く。JWCADが見つからない・起動できない場合は保存先フォルダを開く。"""
    jwcad_exe = ct.JWCAD_EXE
    if os.path.exists(jwcad_exe):
        try:
            subprocess.Popen([jwcad_exe, dxf_path])
            print(f"JWCADで開きました: {dxf_path}")
            return
        except OSError as e:
            print(f"[警告] JWCADの起動に失敗しました（{e}）。保存先フォルダを開きます。")
    else:
        print(f"[警告] JWCADが見つかりません（{jwcad_exe}）。保存先フォルダを開きます。")

    try:
        subprocess.Popen(["explorer", f"/select,{dxf_path}"])
    except OSError as e:
        print(f"[警告] フォルダを開けませんでした: {e}")
    print(f"保存先: {dxf_path}")


def generate(excel_path, target_date):
    """選択したExcelと施工日付を環境変数でmain.pyに渡し、同一プロセス内でmain.pyを実行する。"""
    os.environ["HAIKAN_EXCEL_PATH"] = excel_path
    os.environ["HAIKAN_TARGET_DATE"] = target_date
    print("-" * 56)
    result_globals = runpy.run_path(MAIN_PY_PATH, run_name="__main__")
    print("-" * 56)
    return result_globals.get("output_file_path")


def main():
    print(LINE)
    print(" 配管長略図生成")
    print(LINE)

    excel_path = ask_excel_path()
    if not excel_path:
        print("Excelが選ばれなかったため中止しました。")
        return
    save_last_excel_path(excel_path)
    print(f"使用するExcel: {excel_path}")

    try:
        dates = load_available_dates(excel_path)
    except Exception:
        print("\n----- Excelの読み込みでエラーが発生しました -----")
        traceback.print_exc()
        print_error_hints()
        return

    if not dates:
        print("[!] このExcelには施工日付が入っていないため、略図を作れません。")
        return

    output_path = os.path.join(ct.OUTPUT_DIR, ct.OUTPUT_FILE_NAME)
    print(f"保存先（毎回同じファイル名です。続けて作ると前回分は上書きされます）:\n  {output_path}")

    while True:
        target_date = ask_target_date(dates)
        if target_date is None:
            print("\n終了します。")
            return

        try:
            output_file_path = generate(excel_path, target_date)
        except Exception:
            print("\n----- 略図の生成でエラーが発生しました -----")
            traceback.print_exc()
            print_error_hints()
            print("\n日付を選ぶ画面に戻ります。")
            continue

        if output_file_path and os.path.exists(output_file_path):
            print(f"\nDXFを生成しました: {output_file_path}")
            open_result(output_file_path)
        else:
            print("\n[警告] DXFファイルの生成を確認できませんでした。")

        print("\n続けて別の日付の略図も作れます。終わるときは 0 を入力してください。")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        print("\n----- 予期しないエラーが発生しました -----")
        traceback.print_exc()
    finally:
        try:
            input("\n終了するには Enter キーを押してください...")
        except (EOFError, KeyboardInterrupt):
            pass
