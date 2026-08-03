"""
ISBN 條碼掃描並記錄到 Excel
----------------------------
使用電腦鏡頭即時辨識書本背後的條碼 (EAN-13, ISBN)，
掃到後自動寫入 Excel：
  - 若該 ISBN 已存在 -> 數量 +1
  - 若是新書 -> 新增一列 (ISBN, 數量=1, 首次掃描時間)

按 'q' 結束程式。
"""

import cv2
from pyzbar import pyzbar
from openpyxl import Workbook, load_workbook
from datetime import datetime
import os
import time

EXCEL_FILE = "books.xlsx"
SHEET_NAME = "Books"
CAMERA_INDEX = 0          # 若有多個鏡頭，可改成 1, 2...
SCAN_COOLDOWN_SEC = 2.0   # 同一個 ISBN 掃到後，幾秒內不重複計數，避免手抖多次+1


def load_or_create_workbook():
    """開啟現有 Excel，若不存在則建立新的，並確保有標題列。"""
    if os.path.exists(EXCEL_FILE):
        wb = load_workbook(EXCEL_FILE)
        if SHEET_NAME not in wb.sheetnames:
            ws = wb.create_sheet(SHEET_NAME)
            ws.append(["ISBN", "數量", "首次掃描時間", "最後掃描時間"])
        else:
            ws = wb[SHEET_NAME]
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
        ws.append(["ISBN", "數量", "首次掃描時間", "最後掃描時間"])
    return wb, ws


def find_isbn_row(ws, isbn):
    """在工作表中尋找是否已有此 ISBN，回傳該列的 row index (openpyxl 從1開始)，找不到回傳 None。"""
    for row in range(2, ws.max_row + 1):
        cell_value = ws.cell(row=row, column=1).value
        if cell_value is not None and str(cell_value) == isbn:
            return row
    return None


def is_valid_isbn(code_data, code_type):
    """
    簡單過濾：ISBN 條碼通常是 EAN-13 格式，
    且開頭為 978 或 979 (Bookland EAN)。
    你也可以拿掉這個檢查，改成記錄所有掃到的條碼。
    """
    if code_type != "EAN13":
        return False
    return code_data.startswith("978") or code_data.startswith("979")


def main():
    wb, ws = load_or_create_workbook()

    cap = cv2.VideoCapture(CAMERA_INDEX)
    if not cap.isOpened():
        print("無法開啟鏡頭，請確認 CAMERA_INDEX 是否正確，或鏡頭是否被其他程式占用。")
        return

    print("鏡頭已啟動，將書本背面的條碼對準鏡頭進行掃描。按 'q' 離開並儲存 Excel。")

    last_scanned = {}  # isbn -> 上次記錄的時間戳，用來做冷卻，避免重複+1

    try:
        while True:
            ret, frame = cap.read()
            if not ret:
                print("讀取畫面失敗")
                break

            barcodes = pyzbar.decode(frame)

            for barcode in barcodes:
                x, y, w, h = barcode.rect
                code_data = barcode.data.decode("utf-8")
                code_type = barcode.type

                # 畫框與文字，方便你看到掃描狀態
                cv2.rectangle(frame, (x, y), (x + w, y + h), (0, 255, 0), 2)
                cv2.putText(
                    frame,
                    f"{code_type}: {code_data}",
                    (x, y - 10),
                    cv2.FONT_HERSHEY_SIMPLEX,
                    0.6,
                    (0, 255, 0),
                    2,
                )

                if not is_valid_isbn(code_data, code_type):
                    continue

                now = time.time()
                if code_data in last_scanned and (now - last_scanned[code_data]) < SCAN_COOLDOWN_SEC:
                    continue  # 冷卻中，跳過避免重複計數

                last_scanned[code_data] = now

                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                row = find_isbn_row(ws, code_data)

                if row is not None:
                    # 已存在 -> 數量 +1，更新最後掃描時間
                    current_qty = ws.cell(row=row, column=2).value or 0
                    ws.cell(row=row, column=2).value = current_qty + 1
                    ws.cell(row=row, column=4).value = timestamp
                    print(f"[更新] ISBN {code_data} 數量 -> {current_qty + 1}")
                else:
                    # 新書 -> 新增一列
                    ws.append([code_data, 1, timestamp, timestamp])
                    print(f"[新增] ISBN {code_data} 數量 -> 1")

                # 每次異動就存檔，避免程式意外關閉時遺失資料
                wb.save(EXCEL_FILE)

            cv2.imshow("ISBN Scanner - press 'q' to quit", frame)

            if cv2.waitKey(1) & 0xFF == ord("q"):
                break

    finally:
        cap.release()
        cv2.destroyAllWindows()
        wb.save(EXCEL_FILE)
        print(f"已儲存至 {EXCEL_FILE}")


if __name__ == "__main__":
    main()
