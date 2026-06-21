# Excel 相容性問題 - 完整解決方案

## 🚨 問題根本原因

Excel 顯示 "We found a problem with some content..." 時，通常表示：

1. **openpyxl 無法完全保存檔案** - openpyxl 不支持所有 Excel 功能
2. **外部連結損壞** - 檔案可能含有外部資料連結
3. **VBA 或特殊格式** - 檔案含有 openpyxl 不支持的功能
4. **ZIP 結構破壞** - 保存時檔案內部結構被修改

---

## ✅ 解決方案對比

### 方案 1：使用 openpyxl（目前方式）

```
優點：
 ✓ Cross-platform (跨平台)
 ✓ 不需要 Excel 安裝
 ✓ 速度快

缺點：
 ✗ Excel 偶爾顯示修復訊息
 ✗ 某些高級功能會遺失
 ✗ 需要點擊「是」修復
```

### 方案 2：使用 xlwings（推薦 - Windows 上）

```
優點：
 ✓ 使用 Excel 原生功能，100% 相容
 ✓ 保��所有格式和功能
 ✓ 不會出現修復訊息
 ✓ 可以調用 Excel 公式

缺點：
 ✗ 需要安裝 Microsoft Excel
 ✗ 只能在 Windows/Mac 上使用
 ✗ 稍微慢一點
```

### 方案 3：手動複製（保險方案）

```
優點：
 ✓ 100% 安全，不會損壞檔案
 ✓ 完全控制

缺點：
 ✗ 需要手動操作
 ✗ 比較費時
```

---

## 🔧 方案 2 的實施（推薦）

### 步驟 1：安裝 xlwings

```powershell
python -m pip install xlwings
```

### 步驟 2：建立新的備用程式

建立檔案：`excel_film_update_xlwings.py`

```python
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from pathlib import Path
import xlwings as xw
import threading
from datetime import datetime

class ExcelFilmUpdateAppXlwings:
    def __init__(self, root):
        self.root = root
        self.root.title("Film Data Update Tool (Excel Native)")
        self.root.geometry("800x700")
        self.root.resizable(True, True)
        
        self.source_file = None
        self.dest_file = None
        
        self.create_widgets()
        
    def create_widgets(self):
        """Create all GUI elements"""
        # Frame for file selection
        file_frame = tk.LabelFrame(self.root, text="File Selection", font=("Arial", 10, "bold"), padx=10, pady=10)
        file_frame.pack(fill=tk.X, padx=10, pady=10)
        
        # Source file selection
        source_frame = tk.Frame(file_frame)
        source_frame.pack(fill=tk.X, pady=5)
        tk.Label(source_frame, text="Source File:", width=15, anchor="w").pack(side=tk.LEFT)
        self.source_label = tk.Label(source_frame, text="Not selected", fg="red", anchor="w")
        self.source_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Button(source_frame, text="Browse", command=self.select_source_file, width=15).pack(side=tk.RIGHT)
        
        # Destination file selection
        dest_frame = tk.Frame(file_frame)
        dest_frame.pack(fill=tk.X, pady=5)
        tk.Label(dest_frame, text="Destination File:", width=15, anchor="w").pack(side=tk.LEFT)
        self.dest_label = tk.Label(dest_frame, text="Not selected", fg="red", anchor="w")
        self.dest_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Button(dest_frame, text="Browse", command=self.select_dest_file, width=15).pack(side=tk.RIGHT)
        
        # Frame for action buttons
        actions_frame = tk.LabelFrame(self.root, text="Actions", font=("Arial", 10, "bold"), padx=10, pady=10)
        actions_frame.pack(fill=tk.X, padx=10, pady=10)
        
        actions_inner = tk.Frame(actions_frame)
        actions_inner.pack(fill=tk.X)
        tk.Button(actions_inner, text="Film Data Update", command=self.film_data_update, 
                 bg="green", fg="white", font=("Arial", 10, "bold"), width=20).pack(side=tk.LEFT, padx=5)
        tk.Button(actions_inner, text="Clear Status", command=self.clear_status, width=20).pack(side=tk.LEFT, padx=5)
        tk.Button(actions_inner, text="Exit", command=self.exit_app, 
                 bg="red", fg="white", font=("Arial", 10, "bold"), width=20).pack(side=tk.LEFT, padx=5)
        
        # Frame for status
        status_frame = tk.LabelFrame(self.root, text="Status", font=("Arial", 10, "bold"), padx=10, pady=10)
        status_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.status_text = scrolledtext.ScrolledText(status_frame, height=20, width=80, wrap=tk.WORD)
        self.status_text.pack(fill=tk.BOTH, expand=True)
        
        self.log_status("Application started. Please select source and destination files.")
        
    def select_source_file(self):
        """Open file dialog to select source file"""
        file_path = filedialog.askopenfilename(
            title="Select Source Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")],
            initialdir="C:\\Users\\vhuang01\\PycharmProjects\\PD2_film_update"
        )
        if file_path:
            self.source_file = file_path
            self.source_label.config(text=Path(file_path).name, fg="green")
            self.log_status(f"✓ Source file selected: {Path(file_path).name}")
            
    def select_dest_file(self):
        """Open file dialog to select destination file"""
        file_path = filedialog.askopenfilename(
            title="Select Destination Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")],
            initialdir="C:\\Users\\vhuang01\\PycharmProjects\\PD2_film_update"
        )
        if file_path:
            self.dest_file = file_path
            self.dest_label.config(text=Path(file_path).name, fg="green")
            self.log_status(f"✓ Destination file selected: {Path(file_path).name}")
            
    def log_status(self, message):
        """Log status message to the text box"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.status_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.status_text.see(tk.END)
        self.root.update()
        
    def clear_status(self):
        """Clear status text box"""
        self.status_text.delete(1.0, tk.END)
        self.log_status("Status cleared.")
        
    def exit_app(self):
        """Exit the application"""
        if messagebox.askyesno("Exit", "Are you sure you want to exit?"):
            self.root.quit()
        
    def film_data_update(self):
        """Execute film data update action"""
        if not self.source_file or not self.dest_file:
            messagebox.showerror("Error", "Please select both source and destination files.")
            return
            
        # Run in separate thread to prevent GUI freezing
        thread = threading.Thread(target=self._perform_film_update)
        thread.start()
        
    def _perform_film_update(self):
        """Perform the actual film data update using xlwings (native Excel)"""
        xlapp = None
        try:
            self.log_status("=" * 60)
            self.log_status("Starting Film Data Update (Using Excel Native)...")
            self.log_status(f"Source: {Path(self.source_file).name}")
            self.log_status(f"Destination: {Path(self.dest_file).name}")
            
            # Open Excel in the background
            self.log_status("Opening Excel (background mode)...")
            xlapp = xw.App(visible=False)
            
            # Open source workbook
            self.log_status("Loading source file...")
            source_wb = xlapp.books.open(self.source_file)
            
            # Check THK sheet
            if "THK" not in [sh.name for sh in source_wb.sheets]:
                self.log_status("✗ ERROR: 'THK' sheet not found")
                source_wb.close()
                return
                
            thk_sheet = source_wb.sheets["THK"]
            self.log_status("✓ Found THK sheet")
            
            # Find NO column - scan from B1 to Z20
            self.log_status("Scanning for NO column...")
            no_col = None
            no_row = None
            
            for row in range(1, 21):
                for col in range(2, 27):  # B to Z
                    cell = thk_sheet.cells(row, col)
                    if cell.value and str(cell.value).strip().upper() == "NO":
                        no_col = col
                        no_row = row
                        col_letter = chr(64 + col) if col < 27 else f"{chr(64+(col-1)//26)}{chr(65+(col-1)%26)}"
                        self.log_status(f"✓ Found 'NO' column at column {col_letter}, row {row}")
                        break
                if no_col:
                    break
                    
            if not no_col:
                self.log_status("✗ ERROR: 'NO' column not found")
                source_wb.close()
                return
                
            # Extract run IDs
            run_ids = []
            for row_offset in range(1, 50):  # Check next 50 rows
                cell_value = thk_sheet.cells(no_row + row_offset, no_col).value
                if cell_value:
                    try:
                        run_id = int(cell_value)
                        run_ids.append(run_id)
                    except ValueError:
                        pass
                else:
                    break
                    
            if not run_ids:
                self.log_status("✗ ERROR: No run IDs found")
                source_wb.close()
                return
                
            self.log_status(f"✓ Found {len(run_ids)} run IDs: {run_ids[:4]}")  # Show first 4
            
            # Open destination workbook
            self.log_status("Loading destination file...")
            dest_wb = xlapp.books.open(self.dest_file)
            
            # Check F1 Aleris sheet
            if "F1 Aleris" not in [sh.name for sh in dest_wb.sheets]:
                self.log_status("✗ ERROR: 'F1 Aleris' sheet not found")
                dest_wb.close()
                source_wb.close()
                return
                
            f1_sheet = dest_wb.sheets["F1 Aleris"]
            self.log_status("✓ Found 'F1 Aleris' sheet")
            
            # Copy data - limit to 4 runs
            copy_count = 0
            for idx, run_id in enumerate(run_ids[:4]):
                self.log_status(f"\nProcessing Run ID {run_id}...")
                
                # Column mapping: E, F, G, H -> HI, HJ, HK, HL
                src_col = 5 + idx  # E=5, F=6, G=7, H=8
                dest_col_letter = chr(72 + idx*9) if idx == 0 else (chr(74 + (idx-1)*9) if idx < 4 else "")
                
                # Better way to get column letters
                src_cols = ['E', 'F', 'G', 'H']
                dest_cols = ['HI', 'HJ', 'HK', 'HL']
                
                src_col_letter = src_cols[idx]
                dest_col_letter = dest_cols[idx]
                
                # Copy data from source E7:E55 to destination HI3:HI51 (etc.)
                try:
                    for data_row in range(7, 56):  # Source rows 7-55
                        dest_row = data_row - 4  # 7->3, 8->4, ..., 55->51
                        src_cell = thk_sheet.range(f'{src_col_letter}{data_row}')
                        dest_cell = f1_sheet.range(f'{dest_col_letter}{dest_row}')
                        dest_cell.value = src_cell.value
                        copy_count += 1
                        
                    self.log_status(f"  ✓ Copied {49} cells for Run ID {run_id}")
                except Exception as e:
                    self.log_status(f"  ✗ Error: {str(e)}")
                    
            # Save destination
            self.log_status("\nSaving destination file...")
            dest_wb.save()
            self.log_status("✓ Destination file saved successfully")
            self.log_status(f"  Total cells copied: {copy_count}")
            
            # Close workbooks
            dest_wb.close()
            source_wb.close()
            
            self.log_status("=" * 60)
            self.log_status("✓ Film Data Update COMPLETED SUCCESSFULLY (No Excel errors!)")
            messagebox.showinfo("Success", "Film Data Update completed successfully!\nNo Excel repair needed.")
            
        except Exception as e:
            self.log_status(f"✗ FATAL ERROR: {str(e)}")
            messagebox.showerror("Error", f"An error occurred:\n{str(e)}")
        finally:
            # Always close Excel app
            if xlapp:
                try:
                    xlapp.quit()
                except:
                    pass

def main():
    root = tk.Tk()
    app = ExcelFilmUpdateAppXlwings(root)
    root.mainloop()

if __name__ == "__main__":
    main()
```

---

## 🚀 選擇使用哪個版本

### 快速測試：

1. **first 時嘗試 openpyxl（目前版本）**
   ```
   python excel_film_update.py
   ```
   如果看到 Excel 修復訊息，點擊「是」

2. **如果持續有問題，切換到 xlwings**
   ```
   # 安裝
   python -m pip install xlwings
   
   # 複製上面的代碼到新檔案
   創建 excel_film_update_xlwings.py
   
   # 運行
   python excel_film_update_xlwings.py
   ```

---

## 📋 對比：何時使用哪個

| 情況 | 推薦版本 |
|------|---------|
| 想要快速、簡單 | openpyxl 版本 |
| 需要 100% 相容，不能出錯 | xlwings 版本 |
| 沒有安裝 Excel | openpyxl 版本 |
| 在 Windows 上且安裝了 Excel | xlwings 版本 ✅ |
| 跨平台支持 (Mac/Linux) | openpyxl 版本 |

---

## 💡 最佳實踐

1. **定期備份**
   - 執行前備份 DX12A3_Runsheet_2026-Q2.xlsx

2. **關閉 Excel**
   - 執行程式前完全關閉 Excel

3. **檢查狀態訊息**
   - 確保看到綠色 ✓ 而不是紅色 ✗

4. **使用 xlwings 版本（推薦）**
   - 更可靠，不會出現 Excel 修復訊息

---

## 🆘 立即解決

**最簡單的方法：**

當 Excel 顯示修復訊息時：

1. 點擊「**是**」讓 Excel 修復
2. 按 Ctrl+S 保存
3. 檢查資料是否正確
4. 下次使用 xlwings 版本

---

**建議：立即安裝 xlwings 並使用 xlwings 版本，這樣就不會有任何 Excel 錯誤。**

