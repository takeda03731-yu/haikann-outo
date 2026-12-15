"""
配管長略図生成ツールのデスクトップ起動用ランチャー。

デスクトップのショートカット（または起動用batファイル）から呼び出されることを想定している。

処理の流れ:
  1. ファイル選択ダイアログで使用するExcel（.xlsm/.xlsx）を選ぶ
     （前回選んだファイルを次回の初期値として記憶する）
  2. 施工日付を番号で選ぶ（入力を間違えても終了せず、何度でも選び直せる）
  3. 選んだExcelと日付を環境変数で main.py に渡し、同一プロセスで実行する
  4. 略図をデスクトップの「配管長略図」フォルダに「施工日付.jww」（例: R8.11.27.jww）で保存する
     （同じ名前のファイルがあるときは、上書きするか別名にするかを聞く）
  5. 保存した .jww をJWCADで自動的に開く（JWCADが見つからなければ保存先フォルダを開く）
  6. 生成後は 2. の日付選択画面に戻る。終わるときは日付選択画面で 0 を入力する

DXF（constants.OUTPUT_DIR / OUTPUT_FILE_NAME）も従来通り main.py が出力する。

`python main.py` を直接実行する従来の使い方には一切影響しない
（環境変数が無い場合、main.py は従来通り constants.EXCEL_FILE_NAME と対話入力を使う）。
"""

import os
import re
import sys
import json
import ctypes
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
import jww_writer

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


def open_result(file_path):
    """保存した略図をJWCADで開く。JWCADが見つからない・起動できない場合は保存先フォルダを開く。"""
    jwcad_exe = ct.JWCAD_EXE
    if os.path.exists(jwcad_exe):
        try:
            subprocess.Popen([jwcad_exe, file_path])
            print(f"JWCADで開きました: {file_path}")
            return
        except OSError as e:
            print(f"[警告] JWCADの起動に失敗しました（{e}）。保存先フォルダを開きます。")
    else:
        print(f"[警告] JWCADが見つかりません（{jwcad_exe}）。保存先フォルダを開きます。")

    try:
        subprocess.Popen(["explorer", f"/select,{file_path}"])
    except OSError as e:
        print(f"[警告] フォルダを開けませんでした: {e}")
    print(f"保存先: {file_path}")


def get_desktop_dir():
    """デスクトップの実際の場所を返す（OneDriveでデスクトップが移動されているパソコンにも対応）。"""
    try:
        buf = ctypes.create_unicode_buffer(260)
        # CSIDL_DESKTOPDIRECTORY = 0x10
        if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0 and buf.value:
            return buf.value
    except (AttributeError, OSError):
        pass
    return os.path.join(os.path.expanduser("~"), "Desktop")


def get_jww_save_dir():
    """.jww の保存先（デスクトップの「配管長略図」フォルダ）。"""
    return os.path.join(get_desktop_dir(), ct.JWW_SAVE_FOLDER_NAME)


def decide_jww_path(target_date):
    """保存するファイルのパスを決める。同じ名前のファイルがあれば上書きするか別名にするかを聞く。

    戻り値: 保存先パス（保存をやめる場合は None）
    """
    save_dir = get_jww_save_dir()
    # ファイル名に使えない文字が日付に含まれていた場合の保険（通常の R8.11.27 形式はそのまま）
    base_name = re.sub(r'[\\/:*?"<>|]', "-", str(target_date)).strip() or "配管長略図"
    path = os.path.join(save_dir, base_name + ".jww")
    if not os.path.exists(path):
        return path

    # 別名の候補: R8.11.27(2).jww, R8.11.27(3).jww ...
    n = 2
    while True:
        alt_path = os.path.join(save_dir, f"{base_name}({n}).jww")
        if not os.path.exists(alt_path):
            break
        n += 1

    print(f"\n[!] 同じ名前のファイルが既にあります: {path}")
    print("  1. 上書きする（前のファイルは消えます）")
    print(f"  2. 別の名前で保存する（{os.path.basename(alt_path)}）")
    print("  0. 保存しない")
    while True:
        try:
            answer = input("番号を入力してEnter: ").strip()
        except (EOFError, KeyboardInterrupt):
            return None
        if answer == "1":
            return path
        if answer == "2":
            return alt_path
        if answer == "0":
            return None
        print("[!] 1・2・0 のどれかを入力してください。")


def generate(excel_path, target_date):
    """選択したExcelと施工日付を環境変数でmain.pyに渡し、同一プロセス内でmain.pyを実行する。

    戻り値: main.py 実行後の変数（作った図面 doc を .jww 保存に使う）
    """
    os.environ["HAIKAN_EXCEL_PATH"] = excel_path
    os.environ["HAIKAN_TARGET_DATE"] = target_date
    print("-" * 56)
    result_globals = runpy.run_path(MAIN_PY_PATH, run_name="__main__")
    print("-" * 56)
    return result_globals


def save_and_open_jww(doc, target_date):
    """図面を .jww で保存してJWCADで開く。"""
    jww_path = decide_jww_path(target_date)
    if jww_path is None:
        print("略図(.jww)は保存しませんでした。")
        return

    skipped = jww_writer.save_jww(doc, jww_path)
    print(f"\n略図を保存しました: {jww_path}")
    if skipped:
        print(f"[警告] .jwwに書き出せなかった図形が {len(skipped)} 個あります（種類: {', '.join(sorted(set(skipped)))}）。")
        print("       念のため、DXFの方も確認してください。")
    open_result(jww_path)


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

    print(f"略図の保存先: {get_jww_save_dir()}（ファイル名は 施工日付.jww）")

    while True:
        target_date = ask_target_date(dates)
        if target_date is None:
            print("\n終了します。")
            return

        try:
            result_globals = generate(excel_path, target_date)
        except Exception:
            print("\n----- 略図の生成でエラーが発生しました -----")
            traceback.print_exc()
            print_error_hints()
            print("\n日付を選ぶ画面に戻ります。")
            continue

        doc = result_globals.get("doc")
        if doc is None:
            print("\n[警告] 略図の生成を確認できませんでした。")
        else:
            try:
                save_and_open_jww(doc, target_date)
            except Exception:
                print("\n----- 略図(.jww)の保存でエラーが発生しました -----")
                traceback.print_exc()
                print("\nよくある原因:")
                print(f" ・デスクトップの「{ct.JWW_SAVE_FOLDER_NAME}」フォルダに書き込めない")
                print(f" ・{os.path.basename(jww_writer.TEMPLATE_PATH)} がツールのフォルダに無い")
                dxf_path = result_globals.get("output_file_path")
                if dxf_path and os.path.exists(dxf_path):
                    print(f"\n代わりにDXFを開きます: {dxf_path}")
                    open_result(dxf_path)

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
