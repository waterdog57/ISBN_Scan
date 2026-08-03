# ISBN_Scan

使用電腦鏡頭即時辨識書本背後的 ISBN 條碼，並自動記錄到 Excel。

## 安裝步驟

1. 建立並啟用虛擬環境 (.venv)

   ```bash
   python3 -m venv .venv
   source .venv/bin/activate      # Windows: .venv\Scripts\activate
   ```

2. 安裝相依套件

   ```bash
   pip install -r requirements.txt
   ```

3. 安裝 `pyzbar` 所需的系統函式庫 `zbar`

   - macOS: `brew install zbar`
   - Ubuntu/Debian: `sudo apt-get install libzbar0`
   - Windows: 通常無需額外安裝，`pyzbar` 已內含所需的 DLL

4. 執行程式

   ```bash
   python isbn_scan.py
   ```

   將書本背面的條碼對準鏡頭進行掃描，按 `q` 結束程式並儲存至 `books.xlsx`。