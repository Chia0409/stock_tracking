
import requests
import logging

from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook


# ==========================================
# 1. 基本設定
# ==========================================

API_URL = "https://seat.tpml.edu.tw/sm/service/getAllArea"

# 取得目前 Python 程式所在的資料夾
BASE_DIR = Path(__file__).resolve().parent

# Excel 儲存位置
EXCEL_PATH = BASE_DIR / "Library_Seat_Status.xlsx"

# Log 儲存位置
LOG_PATH = BASE_DIR / "library_fetch.log"

# Excel 工作表名稱
SHEET_NAME = "Library Seat"

# Excel 欄位名稱
COLUMNS = [
    "areaId",
    "branchName",
    "floorName",
    "areaName",
    "freeCount",
    "totalCount",
    "API索取時間"
]


# ==========================================
# 2. 設定 Log
# ==========================================

logging.basicConfig(
    filename=LOG_PATH,
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    encoding="utf-8"
)


# ==========================================
# 3. 向 API 索取資料
# ==========================================

def fetch_api_data():

    request_time = datetime.now()

    response = requests.get(
        API_URL,
        timeout=30
    )

    response.raise_for_status()

    data = response.json()

    if not isinstance(data, list):
        raise ValueError("API 回傳格式錯誤，預期應為 List")

    if not data:
        raise ValueError("API 沒有回傳任何資料")

    # 確認必要欄位是否存在
    for item in data:
        missing_columns = [
            col for col in COLUMNS[:-1]
            if col not in item
        ]

        if missing_columns:
            raise ValueError(
                f"API 缺少必要欄位：{missing_columns}"
            )

    logging.info(f"API 成功取得 {len(data)} 筆資料")

    return data, request_time


# ==========================================
# 4. 建立或讀取 Excel
# ==========================================

def get_workbook():

    if EXCEL_PATH.exists():

        # Excel 已存在：讀取原有檔案
        wb = load_workbook(EXCEL_PATH)

        logging.info("讀取既有 Excel")

    else:

        # Excel 不存在：建立新檔案
        wb = Workbook()

        logging.info("建立新的 Excel")

    # 確認工作表是否存在
    if SHEET_NAME in wb.sheetnames:

        ws = wb[SHEET_NAME]

    else:

        if wb.sheetnames == ["Sheet"] and wb["Sheet"].max_row == 1 and wb["Sheet"]["A1"].value is None:
            ws = wb["Sheet"]
            ws.title = SHEET_NAME
        else:
            ws = wb.create_sheet(SHEET_NAME)

    # 如果工作表是空的，建立欄位名稱
    if ws.max_row == 1 and ws["A1"].value is None:

        ws.append(COLUMNS)

        # 標題列格式
        ws.freeze_panes = "A2"

    else:

        # 避免將不同結構的 Excel 資料混在一起
        existing_columns = [
            ws.cell(row=1, column=i).value
            for i in range(1, len(COLUMNS) + 1)
        ]

        if existing_columns != COLUMNS:
            raise ValueError("Excel 原有欄位與預期欄位不同，停止寫入")

    return wb, ws


# ==========================================
# 5. Append 資料至 Excel
# ==========================================

def append_to_excel(data, request_time):

    wb, ws = get_workbook()

    for item in data:

        row_data = [
            item.get("areaId"),
            item.get("branchName"),
            item.get("floorName"),
            item.get("areaName"),
            item.get("freeCount"),
            item.get("totalCount"),
            request_time
        ]

        # 將資料新增到最後一列
        ws.append(row_data)

        # 設定 API 索取時間格式
        time_cell = ws.cell(
            row=ws.max_row,
            column=7
        )

        time_cell.number_format = "yyyy/mm/dd-hh:mm"

    # 更新 Excel 欄寬
    for column_cells in ws.columns:

        max_length = max(
            len(str(cell.value)) if cell.value is not None else 0
            for cell in column_cells
        )

        ws.column_dimensions[
            column_cells[0].column_letter
        ].width = min(max_length + 3, 35)

    # 更新篩選範圍
    ws.auto_filter.ref = ws.dimensions

    # 儲存 Excel
    wb.save(EXCEL_PATH)

    logging.info(
        f"成功 Append {len(data)} 筆資料至 Excel"
    )


# ==========================================
# 6. 主程式
# ==========================================

def main():

    try:

        print("開始執行圖書館座位資料擷取...")

        # Step 1：取得 API 資料
        data, request_time = fetch_api_data()

        # Step 2：Append 至 Excel
        append_to_excel(data, request_time)

        print(f"成功取得 {len(data)} 筆資料")

        print(
            "API 索取時間：",
            request_time.strftime("%Y/%m/%d-%H:%M")
        )

        print(f"Excel 路徑：{EXCEL_PATH}")

        logging.info("本次程式執行成功")

    except Exception as e:

        print(f"程式執行失敗：{e}")

        logging.exception("本次程式執行失敗")


# ==========================================
# 7. 執行入口
# ==========================================

if __name__ == "__main__":

    main()
