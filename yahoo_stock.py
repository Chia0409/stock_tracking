
import re
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from playwright.sync_api import sync_playwright
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment


# ==========================================
# 1. 基本設定
# ==========================================

URL = "https://tw.stock.yahoo.com/us-market"

BASE_DIR = Path(__file__).resolve().parent

EXCEL_PATH = BASE_DIR / "Yahoo_US_Market.xlsx"

SHEET_NAME = "US Market"

COLUMNS = [
    "股名",
    "股號",
    "股價",
    "漲跌",
    "漲跌幅",
    "擷取時間"
]


# ==========================================
# 2. 數字格式轉換
# ==========================================

def parse_number(value):

    # 去除逗號、貨幣符號及其他非數字字元
    value = value.replace(",", "").replace("−", "-")

    value = re.sub(r"[^0-9.+-]", "", value)

    if not value:
        return None

    return float(value)


def parse_percent(value):

    value = value.replace(",", "").replace("−", "-")

    value = re.sub(r"[^0-9.+-]", "", value)

    if not value:
        return None

    # 例如 0.83% 轉換成 Excel 百分比數值 0.0083
    return float(value) / 100


# ==========================================
# 3. 使用 Playwright 開啟網頁
# ==========================================


def fetch_stock_data():

    stock_data = []

    scrape_time = datetime.now(
        ZoneInfo("Asia/Taipei")
    ).replace(tzinfo=None)

    with sync_playwright() as p:

        browser = p.chromium.launch(
            headless=True
        )

        page = browser.new_page()

        try:

            print("正在開啟 Yahoo 美股頁面...")

            page.goto(
                URL,
                wait_until="domcontentloaded",
                timeout=60000
            )

            # # ==================================
            # # Step 1：尋找正確的 Table
            # # ==================================

            # tables = page.locator("table")

            # target_table = None

            # print(f"網頁共找到 {tables.count()} 個 Table")

            # for i in range(tables.count()):

            #     table = tables.nth(i)

            #     # 取得表頭文字，即使表格目前隱藏
            #     header = table.locator("thead").text_content() or ""

            #     print(
            #         f"Table {i + 1} | "
            #         f"Visible: {table.is_visible()} | "
            #         f"Header: {header[:100]}"
            #     )

            #     # 必須同時符合：
            #     # 1. Table 是可見的
            #     # 2. 表頭包含股名/股號

            #     if (
            #         table.is_visible()
            #         and "股名/股號" in header
            #     ):

            #         target_table = table

            #         print(f"找到目標 Table：{i + 1}")

            #         break

            # if target_table is None:

            #     raise Exception(
            #         "找不到可見的美股資料表，請檢查網頁 HTML"
            #     )

            # # ==================================
            # # Step 2：等待目標 Table 的資料列
            # # ==================================

            # visible_rows = target_table.locator(
            #     "tbody tr:visible"
            # )

            # visible_rows.first.wait_for(
            #     state="visible",
            #     timeout=30000
            # )

            # print(
            #     f"找到 {visible_rows.count()} 筆可見股票資料"
            # )

            # ==================================
            # Step 1：只搜尋 Visible Table
            # ==================================

            tables = page.locator("table:visible")

            print(f"找到 {tables.count()} 個 Visible Table")

            target_table = None

            for i in range(tables.count()):

                table = tables.nth(i)

                header = table.locator("thead").text_content() or ""

                print(f"Table {i + 1}：{header}")

                if "股名/股號" in header:

                    target_table = table

                    print(f"找到目標 Visible Table：{i + 1}")

                    break


            if target_table is None:

                raise Exception("找不到 Visible 美股資料表")


            # ==================================
            # Step 2：只搜尋 Visible 資料列
            # ==================================

            visible_rows = target_table.locator("tbody tr:visible")

            visible_rows.first.wait_for(
                state="visible",
                timeout=30000
            )

            print(f"找到 {visible_rows.count()} 筆可見股票資料")

            # ==================================
            # Step 3：逐筆讀取股票資料
            # ==================================

            for i in range(visible_rows.count()):

                row = visible_rows.nth(i)

                try:

                    # 第一欄：股名與股號
                    th = row.locator("th").first

                    stock_name = th.locator(
                        "span[class*='wrap-break-word']"
                    ).inner_text().strip()

                    stock_code = th.locator(
                        "span[class*='truncate']"
                    ).inner_text().strip()

                    # 其他欄位
                    tds = row.locator("td")

                    if tds.count() < 3:
                        continue

                    price_text = tds.nth(0).inner_text().strip()

                    change_text = tds.nth(1).inner_text().strip()

                    percent_text = tds.nth(2).inner_text().strip()

                    # 數字轉換
                    stock_price = parse_number(price_text)

                    stock_change = parse_number(change_text)

                    stock_percent = parse_percent(percent_text)

                    # 寫入 List
                    stock_data.append({

                        "股名": stock_name,

                        "股號": stock_code,

                        "股價": stock_price,

                        "漲跌": stock_change,

                        "漲跌幅": stock_percent,

                        "擷取時間": scrape_time

                    })

                except Exception as e:

                    print(
                        f"第 {i + 1} 列讀取失敗：{e}"
                    )

                    continue

        finally:

            browser.close()

    if not stock_data:

        raise Exception(
            "沒有取得任何股票資料，請檢查 Selector"
        )

    return stock_data



# ==========================================
# 4. 建立或讀取 Excel
# ==========================================

def get_workbook():

    if EXCEL_PATH.exists():

        wb = load_workbook(EXCEL_PATH)

        print("讀取既有 Excel")

    else:

        wb = Workbook()

        print("建立新的 Excel")

    if SHEET_NAME in wb.sheetnames:

        ws = wb[SHEET_NAME]

    else:

        ws = wb.active

        ws.title = SHEET_NAME

    # 建立標題
    if ws.max_row == 1 and ws["A1"].value is None:

        ws.append(COLUMNS)

        ws.freeze_panes = "A2"

    return wb, ws


# ==========================================
# 5. Append 資料至 Excel
# ==========================================

def save_to_excel(stock_data):

    wb, ws = get_workbook()

    for item in stock_data:

        ws.append([

            item["股名"],

            item["股號"],

            item["股價"],

            item["漲跌"],

            item["漲跌幅"],

            item["擷取時間"]

        ])

        # 設定數字格式
        current_row = ws.max_row

        ws.cell(current_row, 3).number_format = '#,##0.00'

        ws.cell(current_row, 4).number_format = '+#,##0.00;-#,##0.00;0.00'

        ws.cell(current_row, 5).number_format = '0.00%'

        ws.cell(current_row, 6).number_format = 'yyyy/mm/dd-hh:mm'

    # 設定標題格式
    for cell in ws[1]:

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            "solid",
            fgColor="4472C4"
        )

        cell.alignment = Alignment(
            horizontal="center"
        )

    # 自動調整欄寬
    for column_cells in ws.columns:

        max_length = max(
            len(str(cell.value))
            if cell.value is not None else 0
            for cell in column_cells
        )

        ws.column_dimensions[
            column_cells[0].column_letter
        ].width = max_length + 3

    # 設定篩選
    ws.auto_filter.ref = ws.dimensions

    # 儲存 Excel
    wb.save(EXCEL_PATH)

    print(f"成功寫入 {len(stock_data)} 筆資料")


# ==========================================
# 6. 主程式
# ==========================================

def main():

    try:

        print("=" * 40)

        print("Yahoo 美股資料擷取開始")

        # Step 1：抓取股票資料
        data = fetch_stock_data()

        # # Step 2：匯入 Excel
        save_to_excel(data)

        print(f"股票資料筆數：{len(data)}")

        print(f"Excel 路徑：{EXCEL_PATH}")

        print("資料擷取完成！")

        print("=" * 40)

    except Exception as e:

        print(f"執行失敗：{e}")


# ==========================================
# 7. 執行入口
# ==========================================

if __name__ == "__main__":

    main()
