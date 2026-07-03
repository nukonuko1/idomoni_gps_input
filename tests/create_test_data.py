"""
create_test_data.py

gps_to_excel.py を手元で一通り動かして確認するための、
サンプルExcelファイルとサンプル写真(JPEG+GPS EXIF)を生成するスクリプト。

実物の「空間線量率記録表.xlsx」と実際の写真フォルダが手元にない
第1段階の動作確認用。

生成されるもの（tests/test_data/ 以下）:
    test_data/
        空間線量率記録表.xlsx   ... テスト用Excel（サンプル行入り）
        photos/
            257a.JPG          ... 正常系（A列のみ一致）
            257-2a.JPG        ... 正常系（A・B列一致、秒に丸め確認用の小数）
            257-2-3a.JPG      ... 正常系（A・B・C列一致）
            257b.JPG          ... 末尾がaでないため無視される想定
            999a.JPG          ... Excelに該当行がなく「一致行なし」になる想定
            888a.JPG          ... GPS情報を含まないため「GPS情報なし」になる想定
            777a.JPG          ... 南半球のGPS情報を含み、スキップされる想定
            memo.JPG          ... 命名ルールに一致しないため「ルール不一致」になる想定
            500a.JPG          ... Excel側に重複行があり「複数一致」の警告になる想定

必要ライブラリ:
    pip install openpyxl pillow piexif

    ※ piexif はテストデータ生成専用（GPS EXIF埋め込みのため）で、
      本体の gps_to_excel.py 実行には不要です。

実行方法:
    python tests/create_test_data.py
"""

import os

import openpyxl
import piexif
from PIL import Image


BASE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "test_data")
PHOTOS_DIR = os.path.join(BASE_DIR, "photos")
EXCEL_PATH = os.path.join(BASE_DIR, "空間線量率記録表.xlsx")


def make_photo_with_gps(path, lat_deg, lat_min, lat_sec, lat_ref, lon_deg, lon_min, lon_sec, lon_ref):
    """GPS EXIFを埋め込んだダミーのJPEG画像を作成する"""
    # 秒は分母1000のrationalで表現し、小数点第三位までの精度を落とさずEXIFに保持する
    # （丸めのテストはgps_to_excel.py側のround_seconds()で行うため、ここでは丸めない）
    gps_ifd = {
        piexif.GPSIFD.GPSLatitudeRef: lat_ref,
        piexif.GPSIFD.GPSLatitude: [
            (lat_deg, 1),
            (lat_min, 1),
            (int(round(lat_sec * 1000)), 1000),
        ],
        piexif.GPSIFD.GPSLongitudeRef: lon_ref,
        piexif.GPSIFD.GPSLongitude: [
            (lon_deg, 1),
            (lon_min, 1),
            (int(round(lon_sec * 1000)), 1000),
        ],
    }
    exif_dict = {"GPS": gps_ifd}
    exif_bytes = piexif.dump(exif_dict)

    image = Image.new("RGB", (20, 20), color=(120, 120, 120))
    image.save(path, "jpeg", exif=exif_bytes)


def make_photo_without_gps(path):
    """GPS情報を含まないダミーのJPEG画像を作成する"""
    image = Image.new("RGB", (20, 20), color=(200, 200, 200))
    image.save(path, "jpeg")


def create_photos():
    os.makedirs(PHOTOS_DIR, exist_ok=True)

    # 257a.JPG: 東京駅付近の座標（サンプル）
    make_photo_with_gps(
        os.path.join(PHOTOS_DIR, "257a.JPG"),
        35, 41, 22.00, "N",
        139, 46, 40.00, "E",
    )

    # 257-2a.JPG: 秒の丸め確認用（12.345 -> 12.35 になるはず）
    make_photo_with_gps(
        os.path.join(PHOTOS_DIR, "257-2a.JPG"),
        35, 41, 12.345, "N",
        139, 46, 30.344, "E",
    )

    # 257-2-3a.JPG
    make_photo_with_gps(
        os.path.join(PHOTOS_DIR, "257-2-3a.JPG"),
        35, 42, 0.00, "N",
        139, 47, 0.00, "E",
    )

    # 257b.JPG: 末尾がaでないため無視される
    make_photo_with_gps(
        os.path.join(PHOTOS_DIR, "257b.JPG"),
        35, 41, 22.00, "N",
        139, 46, 40.00, "E",
    )

    # 999a.JPG: Excelに該当行がない
    make_photo_with_gps(
        os.path.join(PHOTOS_DIR, "999a.JPG"),
        35, 41, 22.00, "N",
        139, 46, 40.00, "E",
    )

    # 888a.JPG: GPS情報なし
    make_photo_without_gps(os.path.join(PHOTOS_DIR, "888a.JPG"))

    # 777a.JPG: 南半球・西経（日本国内想定に反するのでスキップされる）
    make_photo_with_gps(
        os.path.join(PHOTOS_DIR, "777a.JPG"),
        35, 41, 22.00, "S",
        139, 46, 40.00, "W",
    )

    # memo.JPG: 命名ルールに一致しない
    make_photo_without_gps(os.path.join(PHOTOS_DIR, "memo.JPG"))

    # 500a.JPG: Excel側に重複行があり、複数一致の警告になる
    make_photo_with_gps(
        os.path.join(PHOTOS_DIR, "500a.JPG"),
        35, 41, 22.00, "N",
        139, 46, 40.00, "E",
    )


def create_excel():
    os.makedirs(BASE_DIR, exist_ok=True)

    workbook = openpyxl.Workbook()
    ws = workbook.active
    ws.title = "空間線量率記録表"

    header = ["調査地点", "枝番1", "枝番2"] + [f"列{i}" for i in range(4, 12)] + [
        "北緯度", "北緯分", "北緯秒", "東経度", "東経分", "東経秒",
    ]
    ws.append(header)

    ws.append([257, None, None])   # row2 -> 257a.JPG
    ws.append([257, 2, None])       # row3 -> 257-2a.JPG
    ws.append([257, 2, 3])           # row4 -> 257-2-3a.JPG
    ws.append([500, None, None])   # row5 -> 500a.JPG の重複対象その1
    ws.append([500, None, None])   # row6 -> 500a.JPG の重複対象その2
    # 999 は意図的に用意しない（「一致行なし」を確認するため）

    workbook.save(EXCEL_PATH)


def main():
    create_excel()
    create_photos()
    print("テストデータを作成しました。")
    print(f"  Excel: {EXCEL_PATH}")
    print(f"  写真フォルダ: {PHOTOS_DIR}")
    print("gps_to_excel.py を実行し、上記のExcelファイルと写真フォルダを選択して動作を確認してください。")


if __name__ == "__main__":
    main()
