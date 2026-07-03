"""
gps_to_excel.py

写真(JPEG)のEXIF GPS情報を読み取り、Excelファイル「空間線量率記録表.xlsx」の
該当行に北緯・東経の度分秒を自動入力するスクリプト。

【処理の流れ】
1. 写真フォルダを選択
2. Excelファイルを選択
3. 写真フォルダ内の.JPGファイルを再帰的に走査
4. ファイル名末尾が"a"のもの（例: 257a.JPG / 257-2a.JPG / 257-2-3a.JPG）だけを対象にする
5. 対象写真からEXIFのGPS情報を読み取り、度分秒に分解する
6. Excelファイルの A列(調査地点)・B列(枝番1)・C列(枝番2) と写真ファイル名を照合する
7. 一致する行の L〜Q列にGPS情報を入力する
8. 元のExcelは上書きせず、別名でコピー保存する
9. 処理結果をCSVログとコンソールに出力する

【注意】
- このスクリプトはWindows環境での実行を想定しています。
- 元のExcelファイルの書式・数式をできる限り壊さないよう、
  「ファイルをコピーしてから、コピーしたファイルをopenpyxlで開いて編集する」
  という方式を採用しています。
"""

import os
import re
import csv
import shutil
import traceback
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP

import tkinter as tk
from tkinter import filedialog, messagebox

from PIL import Image, ExifTags

import openpyxl


# =====================================================================
# 設定値（第2段階で実物ファイルを確認しながら調整する箇所）
# =====================================================================

# 入力対象のシート名
SHEET_NAME = "空間線量率記録表"

# データ開始行（1行目が項目名なので2行目から）
HEADER_ROW = 1
DATA_START_ROW = 2

# 照合に使う列番号（A=1, B=2, C=3）
COL_A_POINT = 1   # 調査地点
COL_B_SUB1 = 2    # 枝番1
COL_C_SUB2 = 3    # 枝番2

# GPS情報の入力先列番号（L=12, M=13, N=14, O=15, P=16, Q=17）
COL_LAT_DEG = 12  # L: 北緯・度
COL_LAT_MIN = 13  # M: 北緯・分
COL_LAT_SEC = 14  # N: 北緯・秒
COL_LON_DEG = 15  # O: 東経・度
COL_LON_MIN = 16  # P: 東経・分
COL_LON_SEC = 17  # Q: 東経・秒

# 秒(N列・Q列)のExcel表示形式
SECONDS_NUMBER_FORMAT = "0.00"

# 対象とする写真の拡張子（大文字小文字は区別しない）
TARGET_EXTENSION = ".jpg"

# 写真ファイル名（拡張子除く）のパターン
# 例: 257 / 257-2 / 257-2-3 のあとに英字1文字（末尾がaなら対象、それ以外は無視）
FILENAME_PATTERN = re.compile(r"^(\d+)(?:-(\d+)(?:-(\d+))?)?([A-Za-z])$")

# 保存ファイル名に付ける接尾辞
OUTPUT_SUFFIX = "_GPS入力済み"

# ログCSVのファイル名
LOG_CSV_NAME = "gps_import_log.csv"

# ログCSVの列名
LOG_FIELDS = [
    "写真ファイル名",
    "調査地点",
    "枝番1",
    "枝番2",
    "GPS北緯_度",
    "GPS北緯_分",
    "GPS北緯_秒",
    "GPS東経_度",
    "GPS東経_分",
    "GPS東経_秒",
    "処理結果",
    "メッセージ",
    "Excel行番号",
]


# =====================================================================
# ファイル選択（tkinter）
# =====================================================================

def select_photo_folder():
    """写真フォルダをユーザーに選択させる"""
    folder = filedialog.askdirectory(title="写真フォルダを選択してください")
    return folder if folder else None


def select_excel_file():
    """Excelファイルをユーザーに選択させる"""
    path = filedialog.askopenfilename(
        title="Excelファイル（空間線量率記録表.xlsx）を選択してください",
        filetypes=[("Excelファイル", "*.xlsx")],
    )
    return path if path else None


# =====================================================================
# 写真ファイルの収集
# =====================================================================

def collect_photo_files(photo_dir):
    """写真フォルダ内の.JPGファイルを再帰的に集める（サブフォルダも対象）"""
    photo_files = []
    for root, _dirs, files in os.walk(photo_dir):
        for name in files:
            if name.lower().endswith(TARGET_EXTENSION):
                photo_files.append(os.path.join(root, name))
    return sorted(photo_files)


# =====================================================================
# ファイル名解析
# =====================================================================

def classify_photo_filename(stem):
    """
    拡張子を除いたファイル名を解析する。

    戻り値: (category, point, sub1, sub2)
      category:
        "target"          -> 末尾が"a"で処理対象
        "ignored_suffix"  -> 末尾がa以外（b, cなど）のため無視
        "invalid_pattern" -> そもそも命名ルールに一致しない
      point, sub1, sub2 は文字列（存在しない場合はNone）
    """
    match = FILENAME_PATTERN.match(stem)
    if not match:
        return "invalid_pattern", None, None, None

    point, sub1, sub2, suffix_letter = match.groups()

    if suffix_letter != "a":
        return "ignored_suffix", point, sub1, sub2

    return "target", point, sub1, sub2


# =====================================================================
# EXIF GPS情報の読み取り
# =====================================================================

def get_exif_gps(image_path):
    """
    写真からEXIFのGPS情報を辞書形式で取得する。
    GPS情報が存在しない場合はNoneを返す。
    """
    with Image.open(image_path) as img:
        exif = img.getexif()
        if not exif:
            return None

        gps_ifd = exif.get_ifd(ExifTags.IFD.GPSInfo)
        if not gps_ifd:
            return None

        gps_info = {}
        for tag_id, value in gps_ifd.items():
            tag_name = ExifTags.GPSTAGS.get(tag_id, tag_id)
            gps_info[tag_name] = value

        return gps_info if gps_info else None


def round_seconds(value):
    """
    秒の値を小数点第三位で四捨五入し、小数点第二位までにする。
    Python標準のround()は銀行丸めになりうるため、Decimal + ROUND_HALF_UPを使う。

    例: 12.345 -> 12.35 / 12.344 -> 12.34
    """
    decimal_value = Decimal(str(value))
    rounded = decimal_value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return float(rounded)


def convert_gps_to_dms(gps_info):
    """
    EXIFのGPS情報(度・分・秒のタプル)から、
    北緯・東経それぞれの度・分・秒を取り出す。

    EXIFのGPSLatitude/GPSLongitudeは元々(度, 分, 秒)の3要素タプルなので、
    ここでは型変換と丸め処理のみを行う。

    戻り値: (lat_deg, lat_min, lat_sec, lon_deg, lon_min, lon_sec)
    """
    lat_ref = gps_info.get("GPSLatitudeRef")
    lon_ref = gps_info.get("GPSLongitudeRef")
    lat_raw = gps_info.get("GPSLatitude")
    lon_raw = gps_info.get("GPSLongitude")

    if lat_raw is None or lon_raw is None or lat_ref is None or lon_ref is None:
        raise ValueError("GPS情報が不完全です（緯度・経度・基準のいずれかが欠落）")

    lat_deg = int(round(float(lat_raw[0])))
    lat_min = int(round(float(lat_raw[1])))
    lat_sec = round_seconds(float(lat_raw[2]))

    lon_deg = int(round(float(lon_raw[0])))
    lon_min = int(round(float(lon_raw[1])))
    lon_sec = round_seconds(float(lon_raw[2]))

    return lat_deg, lat_min, lat_sec, lon_deg, lon_min, lon_sec


def is_southern_or_western(gps_info):
    """南緯（S）または西経（W）かどうかを判定する"""
    lat_ref = gps_info.get("GPSLatitudeRef")
    lon_ref = gps_info.get("GPSLongitudeRef")
    return lat_ref != "N" or lon_ref != "E"


# =====================================================================
# Excel照合処理
# =====================================================================

def normalize_cell_value(value):
    """
    Excelセルの値を照合用の文字列に正規化する。
    - 空欄(None) -> ""
    - 数値 -> 整数化して文字列化（257.0 -> "257"）
    - 文字列の数値 -> 整数化して文字列化
    - それ以外の文字列 -> そのまま（前後空白は除去）
    """
    if value is None:
        return ""

    if isinstance(value, (int, float)):
        return str(int(value))

    if isinstance(value, str):
        stripped = value.strip()
        if stripped == "":
            return ""
        try:
            return str(int(float(stripped)))
        except ValueError:
            return stripped

    return str(value)


def find_matching_rows(worksheet, point, sub1, sub2):
    """
    A列・B列・C列を写真ファイル名から得た値と照合し、
    一致する行番号（Excelの行番号、1始まり）の一覧を返す。
    """
    target_a = point or ""
    target_b = sub1 or ""
    target_c = sub2 or ""

    matches = []
    for row in range(DATA_START_ROW, worksheet.max_row + 1):
        a_val = normalize_cell_value(worksheet.cell(row=row, column=COL_A_POINT).value)
        b_val = normalize_cell_value(worksheet.cell(row=row, column=COL_B_SUB1).value)
        c_val = normalize_cell_value(worksheet.cell(row=row, column=COL_C_SUB2).value)

        if a_val == target_a and b_val == target_b and c_val == target_c:
            matches.append(row)

    return matches


def has_existing_gps_values(worksheet, row):
    """L〜Q列のいずれかにすでに値が入っているかを判定する"""
    for col in range(COL_LAT_DEG, COL_LON_SEC + 1):
        value = worksheet.cell(row=row, column=col).value
        if value is not None and value != "":
            return True
    return False


def write_gps_values(worksheet, row, lat_deg, lat_min, lat_sec, lon_deg, lon_min, lon_sec):
    """GPS情報をL〜Q列に書き込む。N列・Q列は表示形式を0.00にする"""
    worksheet.cell(row=row, column=COL_LAT_DEG).value = lat_deg
    worksheet.cell(row=row, column=COL_LAT_MIN).value = lat_min

    cell_lat_sec = worksheet.cell(row=row, column=COL_LAT_SEC)
    cell_lat_sec.value = lat_sec
    cell_lat_sec.number_format = SECONDS_NUMBER_FORMAT

    worksheet.cell(row=row, column=COL_LON_DEG).value = lon_deg
    worksheet.cell(row=row, column=COL_LON_MIN).value = lon_min

    cell_lon_sec = worksheet.cell(row=row, column=COL_LON_SEC)
    cell_lon_sec.value = lon_sec
    cell_lon_sec.number_format = SECONDS_NUMBER_FORMAT


# =====================================================================
# 1枚の写真に対する処理
# =====================================================================

def make_empty_log_row(filename):
    """ログ行の初期値（空欄）を作る"""
    row = {field: "" for field in LOG_FIELDS}
    row["写真ファイル名"] = filename
    return row


def process_single_photo(worksheet, photo_path):
    """
    写真1枚を処理する。

    戻り値: (category, log_row)
      category: "success" / "invalid_pattern" / "ignored_suffix" /
                 "no_gps" / "south_or_west" / "no_match" / "error"
    """
    filename = os.path.basename(photo_path)
    stem, _ext = os.path.splitext(filename)
    log_row = make_empty_log_row(filename)

    try:
        category, point, sub1, sub2 = classify_photo_filename(stem)
        log_row["調査地点"] = point or ""
        log_row["枝番1"] = sub1 or ""
        log_row["枝番2"] = sub2 or ""

        if category == "invalid_pattern":
            log_row["処理結果"] = "スキップ(ファイル名ルール不一致)"
            log_row["メッセージ"] = "ファイル名が命名ルールに一致しません"
            return "invalid_pattern", log_row

        if category == "ignored_suffix":
            log_row["処理結果"] = "無視(a以外)"
            log_row["メッセージ"] = "ファイル名末尾がa以外のため対象外です"
            return "ignored_suffix", log_row

        # ---- ここから category == "target" ----
        try:
            gps_info = get_exif_gps(photo_path)
        except Exception as exc:  # EXIF読み取り時の予期しないエラー
            log_row["処理結果"] = "エラー"
            log_row["メッセージ"] = f"EXIF読み取りエラー: {exc}"
            return "error", log_row

        if not gps_info or "GPSLatitude" not in gps_info or "GPSLongitude" not in gps_info:
            log_row["処理結果"] = "スキップ(GPS情報なし)"
            log_row["メッセージ"] = "EXIFにGPS情報が含まれていません"
            return "no_gps", log_row

        if is_southern_or_western(gps_info):
            log_row["処理結果"] = "スキップ(南緯/西経)"
            lat_ref = gps_info.get("GPSLatitudeRef")
            lon_ref = gps_info.get("GPSLongitudeRef")
            log_row["メッセージ"] = (
                f"日本国内の記録を想定しているため南緯/西経の写真はスキップします "
                f"(GPSLatitudeRef={lat_ref}, GPSLongitudeRef={lon_ref})"
            )
            return "south_or_west", log_row

        try:
            lat_deg, lat_min, lat_sec, lon_deg, lon_min, lon_sec = convert_gps_to_dms(gps_info)
        except Exception as exc:
            log_row["処理結果"] = "エラー"
            log_row["メッセージ"] = f"GPS情報の変換に失敗しました: {exc}"
            return "error", log_row

        log_row["GPS北緯_度"] = lat_deg
        log_row["GPS北緯_分"] = lat_min
        log_row["GPS北緯_秒"] = lat_sec
        log_row["GPS東経_度"] = lon_deg
        log_row["GPS東経_分"] = lon_min
        log_row["GPS東経_秒"] = lon_sec

        matches = find_matching_rows(worksheet, point, sub1, sub2)

        if not matches:
            log_row["処理結果"] = "スキップ(一致行なし)"
            log_row["メッセージ"] = "Excel内に一致する行が見つかりませんでした"
            return "no_match", log_row

        messages = []
        if len(matches) > 1:
            messages.append(
                f"一致する行が複数({len(matches)}件)見つかったため、最初の行のみに入力しました"
            )

        target_row = matches[0]

        if has_existing_gps_values(worksheet, target_row):
            messages.append("既存値あり・上書き")

        write_gps_values(
            worksheet, target_row, lat_deg, lat_min, lat_sec, lon_deg, lon_min, lon_sec
        )

        log_row["処理結果"] = "成功"
        log_row["メッセージ"] = " / ".join(messages) if messages else ""
        log_row["Excel行番号"] = target_row

        return "success", log_row

    except Exception as exc:  # 想定外のエラーはすべてここで捕捉し、処理全体を止めない
        log_row["処理結果"] = "エラー"
        log_row["メッセージ"] = f"予期しないエラー: {exc}"
        return "error", log_row


# =====================================================================
# 保存処理
# =====================================================================

def build_output_excel_path(excel_path):
    """
    出力用Excelファイルのパスを決定する。
    同名ファイルがすでに存在する場合は日時を付けたファイル名にする。
    """
    dir_name = os.path.dirname(excel_path)
    stem, ext = os.path.splitext(os.path.basename(excel_path))

    candidate = os.path.join(dir_name, f"{stem}{OUTPUT_SUFFIX}{ext}")
    if not os.path.exists(candidate):
        return candidate

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return os.path.join(dir_name, f"{stem}{OUTPUT_SUFFIX}_{timestamp}{ext}")


def write_log_csv(log_rows, csv_path):
    """処理ログをCSVに出力する（Excelで文字化けしないようutf-8-sig）"""
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=LOG_FIELDS)
        writer.writeheader()
        writer.writerows(log_rows)


# =====================================================================
# 結果表示
# =====================================================================

def print_summary(counters, output_excel_path, log_csv_path):
    print("\n" + "=" * 50)
    print("処理結果")
    print("=" * 50)
    print(f"入力成功件数                       : {counters['success']}")
    print(f"ファイル名ルールに合わずスキップした件数 : {counters['invalid_pattern']}")
    print(f"a以外のため無視した件数              : {counters['ignored_suffix']}")
    print(f"GPS情報がなかった件数               : {counters['no_gps']}")
    print(f"Excel内に一致する行がなかった件数     : {counters['no_match']}")
    print(f"エラー件数                         : {counters['error']}")
    print(f"南緯/西経のためスキップした件数        : {counters['south_or_west']}")
    print("-" * 50)
    print(f"保存したExcelファイル: {output_excel_path}")
    print(f"保存したログCSV      : {log_csv_path}")
    print("=" * 50)


# =====================================================================
# メイン処理
# =====================================================================

def main():
    root = tk.Tk()
    root.withdraw()  # メインウィンドウは表示しない（ダイアログのみ使う）

    print("写真フォルダを選択してください...")
    photo_dir = select_photo_folder()
    if not photo_dir:
        print("写真フォルダが選択されませんでした。処理を中止します。")
        return

    print("Excelファイルを選択してください...")
    excel_path = select_excel_file()
    if not excel_path:
        print("Excelファイルが選択されませんでした。処理を中止します。")
        return

    print(f"写真フォルダ: {photo_dir}")
    print(f"Excelファイル: {excel_path}")

    # 元のExcelを直接編集しないよう、まずコピーを作成する。
    # コピーしたファイルに対してopenpyxlで読み書きすることで、
    # 元のExcelの書式・数式が壊れるリスクを避ける。
    output_excel_path = build_output_excel_path(excel_path)
    try:
        shutil.copy2(excel_path, output_excel_path)
    except Exception as exc:
        message = f"Excelファイルのコピーに失敗しました: {exc}"
        print(message)
        messagebox.showerror("エラー", message)
        return

    try:
        # data_only=False: 数式をそのまま保持するため
        workbook = openpyxl.load_workbook(output_excel_path, data_only=False)
    except Exception as exc:
        message = f"Excelファイルの読み込みに失敗しました: {exc}"
        print(message)
        messagebox.showerror("エラー", message)
        return

    if SHEET_NAME not in workbook.sheetnames:
        message = (
            f"シート「{SHEET_NAME}」が見つかりません。"
            f"存在するシート: {workbook.sheetnames}"
        )
        print(message)
        messagebox.showerror("エラー", message)
        return

    worksheet = workbook[SHEET_NAME]

    photo_files = collect_photo_files(photo_dir)
    print(f"検出した.JPGファイル数: {len(photo_files)}")

    counters = {
        "success": 0,
        "invalid_pattern": 0,
        "ignored_suffix": 0,
        "no_gps": 0,
        "no_match": 0,
        "error": 0,
        "south_or_west": 0,
    }
    log_rows = []

    for photo_path in photo_files:
        try:
            category, log_row = process_single_photo(worksheet, photo_path)
        except Exception as exc:
            # process_single_photo内で捕捉しきれない想定外の事態への保険
            category = "error"
            log_row = make_empty_log_row(os.path.basename(photo_path))
            log_row["処理結果"] = "エラー"
            log_row["メッセージ"] = f"予期しないエラー: {exc}"
            traceback.print_exc()

        counters[category] += 1
        log_rows.append(log_row)
        print(f"[{log_row['処理結果']}] {log_row['写真ファイル名']} - {log_row['メッセージ']}")

    try:
        workbook.save(output_excel_path)
    except Exception as exc:
        message = f"Excelファイルの保存に失敗しました: {exc}"
        print(message)
        messagebox.showerror("エラー", message)
        return

    log_csv_path = os.path.join(os.path.dirname(output_excel_path), LOG_CSV_NAME)
    try:
        write_log_csv(log_rows, log_csv_path)
    except Exception as exc:
        print(f"ログCSVの保存に失敗しました: {exc}")
        log_csv_path = "(保存失敗)"

    print_summary(counters, output_excel_path, log_csv_path)


if __name__ == "__main__":
    main()
