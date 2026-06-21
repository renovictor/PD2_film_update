# 影片資料更新工具 - ��碼解釋 (繁體中文)

## 目錄
1. [概述](#概述)
2. [程式結構](#程式結構)
3. [進口模組](#進口模組)
4. [類別說明](#類別說明)
5. [函數詳解](#函數詳解)
6. [資料流程](#資料流程)
7. [重要概念](#重要概念)

---

## 概述

這是一個 Python GUI 應用程式，用於將源 Excel 文件中的部分資料複製到目標 Excel 文件。

**主要功能：**
- 讓使用者選擇���文件和目標文件
- 從源文件的 THK 工作表中提取運行 ID（NO 列）
- ��據運行 ID，複製對應的資料列到目標文件的 F1 Aleris 工作表
- 自動保存目標文件
- 提供實時狀態日誌

---

## 程式結構

```
excel_film_update.py
    ├── 進口模組
    ├── ExcelFilmUpdateApp 類別 (主要應用程式類別)
    │   ├── __init__()           (初始化)
    │   ├── create_widgets()     (建立 GUI 元素)
    │   ├── select_source_file() (選擇源文件)
    │   ├── select_dest_file()   (選擇目標文件)
    │   ├── log_status()         (記錄狀態)
    │   ├── clear_status()       (清除狀態)
    │   ├── exit_app()           (離開應用程式)
    │   ├── film_data_update()   (觸發資料更新)
    │   └── _perform_film_update() (執行實際更新)
    └── main()                   (主函數)
```

---

## 進口模組

```python
import tkinter as tk                          # GUI 框架
from tkinter import filedialog, messagebox, scrolledtext  # GUI 對話框元件
from pathlib import Path                      # 路徑操作
import openpyxl                               # Excel 檔案讀寫
from openpyxl.utils import get_column_letter, column_index_from_string  # 欄位轉換工具
import os                                     # 作業系統操作
import threading                              # 多執行緒（防止 GUI 凍結）
from datetime import datetime                 # 時間戳記
```

| 模組 | 用途 |
|------|------|
| `tkinter` | 建立圖形使用者介面 (GUI) |
| `filedialog` | 檔案選擇對話框 |
| `messagebox` | 訊息方塊和警告 |
| `scrolledtext` | 可滾動的文字區域 |
| `openpyxl` | 讀取和寫入 Excel 檔案 |
| `threading` | 在背景執行長時間操作 |
| `datetime` | 產生時間戳記 |

---

## 類別說明

### ExcelFilmUpdateApp ��別

這是主應用程式類別，管理整個 GUI 和業務邏輯。

```python
class ExcelFilmUpdateApp:
    def __init__(self, root):
        # 初始化應用程式
```

**屬性：**
- `self.root` - 根 Tkinter 視窗
- `self.source_file` - 源 Excel 檔案路徑
- `self.dest_file` - 目標 Excel 檔案路徑

---

## 函數詳解

### 1. `__init__(self, root)` - 初始化

```python
def __init__(self, root):
    self.root = root
    self.root.title("Film Data Update Tool")          # 設定視窗標題
    self.root.geometry("800x700")                     # 設定視窗大小
    self.root.resizable(True, True)                   # 允許調整視窗大小
    
    self.source_file = None                           # 初始化源檔案為 None
    self.dest_file = None                             # 初始化目標檔案為 None
    
    self.create_widgets()                             # 建立 GUI 元素
```

**功能：**
- 設定應用程式視窗的標題、大小和是否可調整
- 初始化檔案路徑變數
- 呼叫 `create_widgets()` 來建立所有 GUI 元素

---

### 2. `create_widgets(self)` - 建立 GUI 元素

```python
def create_widgets(self):
    # 建立檔案選擇區域
    file_frame = tk.LabelFrame(...)      # 帶標籤的框架
    
    # 源檔案選擇
    source_frame = tk.Frame(file_frame)
    tk.Label(..., text="Source File:")   # 標籤
    self.source_label = tk.Label(...)    # 顯示選定的檔案名稱
    tk.Button(..., text="Browse", ...)   # 瀏覽按鈕
    
    # 目標檔案選擇
    dest_frame = tk.Frame(file_frame)
    tk.Label(..., text="Destination File:")
    self.dest_label = tk.Label(...)
    tk.Button(..., text="Browse", ...)
    
    # 動作按鈕
    actions_frame = tk.LabelFrame(...)
    tk.Button(..., text="Film Data Update", bg="green")   # 綠色按鈕
    tk.Button(..., text="Clear Status")                   # 清除狀態按鈕
    tk.Button(..., text="Exit", bg="red")                 # 紅色離開按鈕
    
    # 狀態文字區域
    status_frame = tk.LabelFrame(...)
    self.status_text = scrolledtext.ScrolledText(...)     # 可滾動的文字框
```

**GUI 佈局：**
```
┌─────────────────────────────────────────┐
│ 【檔案選擇】                              │
│ 源檔案: [未選擇] [瀏覽]                    │
│ 目標檔案: [未選擇] [瀏覽]                  │
├─────────────────────────────────────────┤
│ 【動作】                                 │
│ [影片資料更新] [清除狀態] [離開]            │
├─────────────────────────────────────────┤
│ 【狀態】                                 │
│ [可滾動的文字區域 - 顯示日誌]               │
│                                         │
│                                         │
└────────────��────────────────────────────┘
```

---

### 3. `select_source_file(self)` - 選擇源檔案

```python
def select_source_file(self):
    file_path = filedialog.askopenfilename(
        title="Select Source Excel File",
        filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")],
        initialdir="C:\\Users\\vhuang01\\PycharmProjects\\PD2_film_update"
    )
    if file_path:
        self.source_file = file_path              # 儲存檔案路徑
        self.source_label.config(
            text=Path(file_path).name,            # 只顯示檔案名稱
            fg="green"                            # 綠色文字表示成功
        )
        self.log_status(f"✓ Source file selected: {Path(file_path).name}")
```

**步驟：**
1. 開啟檔案選擇對話框
2. 使用者選擇 Excel 檔案
3. 儲存檔案路徑到 `self.source_file`
4. 更新標籤顯示檔案名稱（綠色）
5. 記錄狀態

---

### 4. `select_dest_file(self)` - 選擇目標檔案

```python
def select_dest_file(self):
    # 同 select_source_file()，但儲存到 self.dest_file
```

**差異：** 只是將檔案儲存到不同變數 `self.dest_file`

---

### 5. `log_status(self, message)` - 記錄狀態

```python
def log_status(self, message):
    timestamp = datetime.now().strftime("%H:%M:%S")  # 取得目前時間 HH:MM:SS
    self.status_text.insert(
        tk.END,                                       # 在文字框末尾插入
        f"[{timestamp}] {message}\n"                  # 格式: [時間] 訊息
    )
    self.status_text.see(tk.END)                      # 自動捲動到最下方
    self.root.update()                                # 立即更新 GUI
```

**例子：**
```
[10:27:11] 應用程式已啟動
[10:27:04] ✓ Source file selected: DEMO12_PM3BN0492-95 (1).xlsx
[10:27:07] ✓ Destination file selected: DX12A3_Runsheet_2026-Q2.xlsx
```

---

### 6. `clear_status(self)` - 清除狀態

```python
def clear_status(self):
    self.status_text.delete(1.0, tk.END)  # 刪除從開始到結尾的所有文字
    self.log_status("Status cleared.")     # 記錄清除動作
```

---

### 7. `exit_app(self)` - 離開應用程式

```python
def exit_app(self):
    if messagebox.askyesno("Exit", "Are you sure you want to exit?"):
        # 如果使用者點擊 Yes，就離開應用程式
        self.root.quit()
```

**流程：**
1. 顯示確認對話框 ("您確定要離開嗎？")
2. 如果使用者按 Yes，就關閉應用程式

---

### 8. `film_data_update(self)` - 觸發資料更新

```python
def film_data_update(self):
    if not self.source_file or not self.dest_file:
        messagebox.showerror("Error", "Please select both source and destination files.")
        return
    
    # 在另一個執行緒中執行，以防止 GUI 凍結
    thread = threading.Thread(target=self._perform_film_update)
    thread.start()
```

**功能：**
- 檢查兩個檔案是否都已選擇
- 在背景執行緒中呼叫 `_perform_film_update()`
- 防止 GUI 凍結

**為什麼需要執行緒？**
- 讀取和處理 Excel 檔案可能需要幾秒鐘
- 如果在主執行緒中執行，GUI 會凍結無法響應
- 使用背景執行緒可以保持 GUI 反應靈敏

---

### 9. `_perform_film_update(self)` - 執行實際更新（核心邏輯）

這是最複雜的函數，包含整個業務邏輯。分三個階段：

#### **第一階段：載入源檔案並查找 NO 列**

```python
# 載入兩個工作簿：
source_wb = openpyxl.load_workbook(self.source_file)
    # 正常載入，用於檢查結構

source_wb_values = openpyxl.load_workbook(self.source_file, data_only=True)
    # data_only=True: 讀取公式計算結果，不讀取公式本身

# 檢查 THK 工作表
if "THK" not in source_wb.sheetnames:
    # 工作表不存在時報錯
    return

thk_sheet = source_wb["THK"]          # 用於檢查結構
thk_values = source_wb_values["THK"]  # 用於提取值

# 查找 "NO" 列（包含運行 ID）
for row in thk_sheet.iter_rows(min_row=1, max_row=20):
    for cell in row:
        if cell.value and str(cell.value).strip().upper() == "NO":
            no_col = cell.column  # 欄位編號 (例: 2 代表 B 欄)
            no_row = cell.row     # 列號 (例: 5)
```

**data_only=True 的重要性：**
- 沒有 `data_only=True`: 讀到 `=E7*F7` (公式)
- 有 `data_only=True`: 讀到 `42` (計算結果)
- 這樣複製的是值，不是公式

#### **第二階段：提取運行 ID**

```python
run_ids = {}  # 字典: {運行ID: 列號}

# 從 NO 列下方開始
start_row = no_row + 1  # 例: 如果 NO 在第 5 列，就從第 6 列開始

for row in thk_sheet.iter_rows(min_row=start_row):
    no_cell = row[no_col - 1]  # 取得該列的 NO 值
    if no_cell.value:
        try:
            run_id = int(no_cell.value)       # 轉換為整數 (例: 492)
            row_num = no_cell.row             # 記錄行數
            run_ids[run_id] = row_num         # 儲存對應關係
        except ValueError:
            pass  # 忽略非整數的值

# 結果例子:
# run_ids = {
#     492: 6,
#     493: 7,
#     494: 8,
#     495: 9
# }
```

#### **第三階段：複製資料**

```python
source_start_col = "E"    # 源檔案地 1 個運行 ID 從 E 列開始
dest_start_col = "HI"     # 目標檔案地 1 個運行 ID 在 HI 列

# 對每個運行 ID 進行處理
for idx, run_id in enumerate(sorted(run_ids.keys())):
    # idx = 0, 1, 2, 3 ...
    # run_id = 492, 493, 494, 495 ...
    
    # 計算源欄和目標欄
    src_col = get_column_letter(
        column_index_from_string(source_start_col) + idx
    )
    # idx=0: E + 0 = E (欄 5)
    # idx=1: E + 1 = F (欄 6)
    # idx=2: E + 2 = G (欄 7)
    # idx=3: E + 3 = H (欄 8)
    
    dest_col = get_column_letter(
        column_index_from_string(dest_start_col) + idx
    )
    # idx=0: HI + 0 = HI
    # idx=1: HI + 1 = HJ
    # idx=2: HI + 2 = HK
    # idx=3: HI + 3 = HL
    
    # 複製每一列資料
    for i, src_row in enumerate(range(7, 56)):  # 源: 第 7-55 列
        src_cell = thk_values[f"{src_col}{src_row}"]  # 例: E7, E8, ...
        dest_row = 3 + i                              # 目標: 第 3-51 列
        dest_cell = f1_sheet[f"{dest_col}{dest_row}"]
        dest_cell.value = src_cell.value              # 複製值

# 對應關係:
# Run 492 (idx=0): 源 E7:E55 → 目標 HI3:HI51
# Run 493 (idx=1): 源 F7:F55 → 目標 HJ3:HJ51
# Run 494 (idx=2): 源 G7:G55 → 目標 HK3:HK51
# Run 495 (idx=3): 源 H7:H55 → 目標 HL3:HL51
```

#### **第四階段：保存目標檔案**

```python
dest_wb.save(self.dest_file)
```

---

## 資料流程

```
┌─────────────────────────────────────────────┐
│ 1. 使用者點擊 "Film Data Update"            │
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│ 2. 在背景執行緒中執行 _perform_film_update()│
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│ 3. 載入源 Excel 檔案                        │
│    - 讀取結構: source_wb                    │
│    - 讀取值: source_wb_values (data_only)  │
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│ 4. 在 THK 工作表中找到 NO 列                │
│    - 掃描前 20 列尋找 "NO" 標頭            │
│    - 記錄欄號和列號                        │
└──────��───────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│ 5. 提取所有運行 ID (NO 列下的值)            │
│    - 例: [492, 493, 494, 495]              │
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│ 6. 載入目標 Excel 檔案                      │
│    - 檢查 F1 Aleris 工作表是否存在         │
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│ 7. 對每個運行 ID:                           │
│    - 計算源欄: E, F, G, H ...              │
│    - 計算目標欄: HI, HJ, HK, HL ...        │
│    - 複製源列 7-55 到目標列 3-51           │
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│ 8. 保存目標 Excel 檔案                      │
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│ 9. 顯示完成訊息                              │
└─────────────────────────────────────────────┘
```

---

## 重要概念

### 1. **執行緒 (Threading)**

```python
thread = threading.Thread(target=self._perform_film_update)
thread.start()
```

為什麼使用執行緒？
- 主執行緒負責 GUI 響應
- Excel 檔案操作在背景執行緒中進行
- 使用者可以看到實時進度，GUI 不會凍結

### 2. **data_only=True**

```python
source_wb_values = openpyxl.load_workbook(self.source_file, data_only=True)
```

作用：
- 讀取公式的計算結果，而不是公式本身
- 例：單元格包含 `=2+2`，正常讀取得 `"=2+2"`，data_only 讀取得 `4`
- 必須使用計算過的值（Excel 儲存在檔案中的緩存值）

### 3. **列和欄的對應**

```
# 欄的轉換
column_index_from_string("HI") = 216  (數字)
get_column_letter(216) = "HI"         (���母)

# 例子
E (5) + 0 = 5 (E)
E (5) + 1 = 6 (F)
E (5) + 2 = 7 (G)
E (5) + 3 = 8 (H)
```

### 4. **列號映射**

源資料：7 到 55 列 (共 49 列)
目標位置：3 到 51 列 (共 49 列)

```
源第 7 列 → 目標第 3 列 (3 = 7 - 4)
源第 8 列 → 目標第 4 列 (4 = 8 - 4)
...
源第 55 列 → 目標第 51 列 (51 = 55 - 4)
```

程式中：
```python
for i, src_row in enumerate(range(7, 56)):
    dest_row = 3 + i
```

### 5. **錯誤處理**

```python
try:
    # 執行操作
except Exception as e:
    self.log_status(f"✗ ERROR: {str(e)}")
    messagebox.showerror("Error", f"An error occurred:\n{str(e)}")
```

捕捉所有可能的錯誤並顯示詳細訊息。

---

## 主函數

```python
def main():
    root = tk.Tk()  # 建立 Tkinter 根視窗
    app = ExcelFilmUpdateApp(root)  # 建立應用程式實例
    root.mainloop()  # 啟動 GUI 事件迴圈

if __name__ == "__main__":
    main()
```

**執行流程：**
1. 建立 Tkinter 根視窗
2. 建立 ExcelFilmUpdateApp 實例 (此時 `__init__` 和 `create_widgets()` 被呼叫)
3. 啟動事件迴圈 (等待使用者互動)
4. 程式一直運行直到使用者關閉視窗

---

## 快速參考

| 組件 | 說明 |
|------|------|
| `thk_sheet` | 用於結構檢查的源工作表物件 |
| `thk_values` | 用於提取值的源工作表物件 (data_only) |
| `no_col` | NO 列的欄號 |
| `no_row` | NO 列的列號 |
| `run_ids` | 字典，映射運行 ID 到列號 |
| `src_col` | 源檔案中目前處理的欄字母 |
| `dest_col` | 目標檔案中目前處理的欄字母 |
| `src_row` | 源檔案中目前處理的列號 |
| `dest_row` | 目標檔案中目前處理的列號 |

---

## 常見問題 (FAQ)

**Q: 為什麼複製出來的是空白？**
A: 可能是源檔案中的公式計算結果沒有被 Excel 緩存。解決方法：
1. 在 Excel 中開啟源檔案
2. 按 F9 重新計算所有公式
3. 保存檔案
4. 重新執行程式

**Q: 為什麼程式這麼慢？**
A: 開啟 Excel 檔案（特別是大檔案）需要時間。程式在背景執行以保持 GUI 響應。

**Q: 可以複製公式嗎？**
A: 目前程式只複製值。如果需要複製公式，需要修改程式使用不含 `data_only=True` 的工作簿。

**Q: 支援其他工作表名稱嗎？**
A: 目前程式硬編碼為 "THK" 和 "F1 Aleris"。如果需要支援其他工作表，可以修改程式。

---

## ��論

這個程式利用 openpyxl 庫實現了 Excel 自動化操作，通過 Tkinter 提供了易用的 GUI 介面，使用執行緒保持介面並發性。核心邏輯是根據源檔案中的運行 ID 自動對應複製相應的資料列，大大簡化了重複性的手動操作。

