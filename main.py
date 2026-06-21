from datetime import datetime
from pathlib import Path

import pandas as pd
import requests
from bs4 import BeautifulSoup


# 台灣銀行牌告匯率網頁網址
url = "https://rate.bot.com.tw/xrt?Lang=zh-TW"

# 要儲存匯率資料的 Excel 檔案名稱
excel_file = Path("rate.xlsx")

try:
    # 使用 requests 抓取網頁內容
    # timeout=10 表示最多等待 10 秒，避免網路異常時程式卡住太久
    response = requests.get(url, timeout=10)

    # 如果 HTTP 狀態碼不是 200，例如 404 或 500，這行會主動丟出錯誤
    response.raise_for_status()

    # 台灣銀行網頁使用 UTF-8 編碼，直接指定可避免自動判斷造成中文亂碼
    response.encoding = "UTF-8"

    # 使用 BeautifulSoup 解析 HTML 文字
    soup = BeautifulSoup(response.text, "html.parser")

    # 台灣銀行的匯率資料放在表格中
    # 每一個 tr 通常代表一種貨幣，例如美金、日圓、港幣等
    rows = soup.select("table tbody tr")

    usd_row = None

    # 逐列檢查表格內容，找出包含 USD 的那一列
    for row in rows:
        row_text = row.get_text(" ", strip=True)

        if "USD" in row_text:
            usd_row = row
            break

    # 如果找不到 USD 資料，代表網頁結構可能改變，或資料沒有成功載入
    if usd_row is None:
        print("錯誤：找不到美元（USD）的匯率資料。")
    else:
        # 取得美元那一列中的所有 td 欄位
        columns = usd_row.select("td")

        # 台灣銀行表格欄位位置：
        # columns[0] = 幣別
        # columns[1] = 現金買入
        # columns[2] = 現金賣出
        # columns[3] = 即期買入
        # columns[4] = 即期賣出
        if len(columns) < 5:
            print("錯誤：美元（USD）的匯率欄位不完整。")
        else:
            # get_text() 取得的是字串，例如 "31.055"
            # 寫入 Excel 前先轉成 float，Excel 才能直接計算、排序與畫圖
            currency = "USD"
            cash_buy = float(columns[1].get_text(strip=True).replace(",", ""))
            cash_sell = float(columns[2].get_text(strip=True).replace(",", ""))
            spot_buy = float(columns[3].get_text(strip=True).replace(",", ""))
            spot_sell = float(columns[4].get_text(strip=True).replace(",", ""))

            # 取得目前日期時間
            # 這裡保留 datetime 型態，不先轉成字串，寫入 Excel 後會是日期時間格式
            now = datetime.now()

            # 建立一筆新的資料，欄位名稱會成為 Excel 的標題列
            new_data = {
                "日期時間": [now],
                "幣別": [currency],
                "現金買入": [cash_buy],
                "現金賣出": [cash_sell],
                "即期買入": [spot_buy],
                "即期賣出": [spot_sell],
            }

            # 將新資料轉成 pandas 的 DataFrame，方便寫入 Excel
            new_df = pd.DataFrame(new_data)

            # 如果 rate.xlsx 已經存在，就先讀取舊資料，再把新資料接在最後一列
            if excel_file.exists():
                old_df = pd.read_excel(excel_file, engine="openpyxl")
                final_df = pd.concat([old_df, new_df], ignore_index=True)
            else:
                # 如果 rate.xlsx 不存在，就直接使用新資料建立 Excel
                final_df = new_df

            # 保險起見，再次指定匯率欄位為數字
            # 如果舊 Excel 曾經存過文字格式，這段也會盡量轉成可計算的數字欄位
            rate_columns = ["現金買入", "現金賣出", "即期買入", "即期賣出"]
            final_df[rate_columns] = final_df[rate_columns].apply(pd.to_numeric, errors="coerce")

            # 將資料寫入 Excel
            # index=False 表示不要把 pandas 自動產生的索引欄寫進 Excel
            # engine="openpyxl" 表示使用 openpyxl 處理 .xlsx 檔案
            final_df.to_excel(excel_file, index=False, engine="openpyxl")

            # 保留原本印出美元匯率的功能，讓使用者執行時能直接看到結果
            print("美元（USD）匯率")
            print("現金買入：", cash_buy)
            print("現金賣出：", cash_sell)
            print("即期買入：", spot_buy)
            print("即期賣出：", spot_sell)
            print("已將資料存入：", excel_file)

except requests.exceptions.RequestException as error:
    # requests 相關錯誤，例如連線失敗、逾時、HTTP 狀態碼錯誤等
    print("錯誤：抓取台灣銀行牌告匯率網頁失敗。")
    print("詳細錯誤：", error)
except ValueError as error:
    # float() 轉換失敗時會進到這裡，通常代表網頁上的匯率不是正常數字
    print("錯誤：匯率資料無法轉換成數字。")
    print("詳細錯誤：", error)
except Exception as error:
    # 其他錯誤，例如網頁結構改變、Excel 檔案無法讀寫、套件缺少等
    print("錯誤：程式執行時發生問題。")
    print("詳細錯誤：", error)
