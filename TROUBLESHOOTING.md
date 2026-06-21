# 影片資料更新工具 - 故障排除指南 (繁體中文)

## 問題：Excel 錯誤訊息 - "We found a problem with some content..."

當 Excel 顯示��下訊息時：
```
We found a problem with some content in 'DX12A3_Runsheet_2026-Q2.xlsx'. 
Do you want us to try to recover as much as we can? 
If you trust the source of this workbook, click Yes.
```

### 📋 原因分析

此錯誤通常由以下因素引起：

| 原因 | 說明 | 解決方案 |
|------|------|---------|
| **VBA 巨集損壞** | 檔案含有 VBA 宏，openpyxl 無法正確保存 | 使用 keep_vba=True 參數 ✓ |
| **外部連結丟失** | 檔案有外部連結或資料來源，被 openpyxl 移除 | 手動重新建立連結 |
| **資料驗證遺失** | 資料驗證規則未被保存 | 需要手動重新設定 |
| **條件格式化遺失** | 條件格式未被保存 | 需要手動重新設定 |
| **檔案未正確關閉** | 多個程序同時存取檔案 | 等待程序完全關閉 |
| **檔案已損壞** | 原始檔案本身有問題 | 使用備份或修復 |

---

## ✅ 解決方案

### 解決方案 1：已經應用的程式代碼修復

程式已更新為：
- ✓ 使用 `keep_vba=True` 保存 VBA 宏
- ✓ 明確關閉所有工作簿
- ✓ 添加備用保存方法
- ✓ 更好的錯誤處理

### 解決方案 2：修復現有目標檔案

1. **在 Excel 中開啟目標檔案**
   ```
   DX12A3_Runsheet_2026-Q2.xlsx
   ```

2. **點擊「是」恢復檔案**
   - Excel 會嘗試恢復檔案內容

3. **檔案恢復後，執行以下操作：**
   ```
   按 F9 重新計算公式
   Ctrl+S 保存檔案
   ```

### 解決方案 3：跳過恢復，使用更安全的備份

1. **關閉 Excel 而不保存** (點擊「否」)

2. **使用備份**
   ```
   檢查是否有 DX12A3_Runsheet_2026-Q2 的備份副本
   如果有，復製備份作為新的目標檔案
   ```

3. **重新執行程式**
   ```
   使用新的目標檔案副本再次運行程式
   ```

### 解決方案 4：檔案包含敏感功能時

如果目標檔案包含以下任何功能，需要特別處理：

#### **含有 VBA 宏**
- ✓ 程式已更新為使用 `keep_vba=True`
- 確保宏在 Excel 中不被禁用

#### **含有外部資料連結**
1. 開啟目標檔案
2. 數據選項卡 → 編輯連結
3. 檢查並重新建立連結

#### **含有資料驗證規則**
- openpyxl 會保存驗證規則
- 如果遺失，在 Excel 中手動重新設定

#### **含有條件格式化**
- openpyxl 支持條件格式
- 如果遺失，在 Excel 中手動重新設定

---

## 🔍 診斷步驟

### 步驟 1：檢查檔案大小

```powershell
# 開啟 PowerShell
# 檢查源和目標檔案大小
Get-Item "C:\Users\vhuang01\PycharmProjects\PD2_film_update\DEMO12_PM3BN0492-95 (1).xlsx" | Select-Object Length
Get-Item "C:\Users\vhuang01\PycharmProjects\PD2_film_update\DX12A3_Runsheet_2026-Q2.xlsx" | Select-Object Length
```

如果目標檔案大小異常變化，可能表示檔案損壞。

### 步驟 2：測試簡單情況

1. **新建一個簡單的 Excel 檔案**
   - 在 C 欄放置一些測試資料
   - 保存為 `test_dest.xlsx`

2. **使用程式複製資料**
   - 使用源檔案和 `test_dest.xlsx` 作為目標
   - 檢查是否成功

3. **如果成功**
   - 原始目標檔案可能有複雜的結構
   - 嘗試備份原始文件，在簡化版本上工作

---

## 🛠️ 程式改進已應用

### 改進 1：保存 VBA 宏

```python
# 之前
dest_wb = openpyxl.load_workbook(self.dest_file)

# 之後 ✓
dest_wb = openpyxl.load_workbook(self.dest_file, keep_vba=True)
```

### 改進 2：明確關閉檔案

```python
dest_wb.save(self.dest_file)
dest_wb.close()          # ✓ 明確關閉
source_wb.close()        # ✓ 明確關閉
source_wb_values.close() # ✓ 明確關閉
```

### 改進 3：備用保存方法

```python
try:
    dest_wb.save(self.dest_file)
    dest_wb.close()
except Exception as save_error:
    # 嘗試備用方法
    dest_wb.save(self.dest_file)
```

---

## 📝 預防措施

雖然 openpyxl 已改進，但為了安全起見：

### 1. **始終保持備份**
```
在執行程式前備份目標檔案
例：DX12A3_Runsheet_2026-Q2_BACKUP.xlsx
```

### 2. **在執行前清潔檔案**
```
1. 在 Excel 中開啟目標檔案
2. 保存檔案（Ctrl+S）
3. 關閉 Excel
4. 等待 5 秒
5. 執行程式
```

### 3. **避免同時開啟檔案**
```
✗ 不要在 Excel 中開著檔案並同時執行程式
✓ 關閉 Excel → 執行程式 → 程式完成後開啟檔案
```

### 4. **定期檢查檔案完整性**
```
程式狀態訊息：
✓ Destination file saved successfully   (成功)
✗ Error copying data...                 (有問題)
```

---

## 🆘 如果問題仍未解決

### 選項 A：損壞檔案修復

1. **下載 Excel 修復工具**
   ```
   使用 Excel 內置修復功能：
   檔案 → 開啟 → 選擇檔案 → 開啟旁邊的向下箭頭 → 開啟並修復
   ```

2. **使用線上修復**
   ```
   上傳檔案到線上修復服務（如果允許的話）
   ```

### 選項 B：重建檔���

1. **複製內容到新檔案**
   ```
   1. 在 Excel 中開啟目標檔案（點擊"是"恢復）
   2. Ctrl+A 全選所有內容
   3. Ctrl+C 複製
   4. 新建 Excel 檔案
   5. Ctrl+V 貼上
   6. 保存為新名稱
   ```

2. **使用新檔案作為目標**
   ```
   使用新建檔案執行程式
   ```

### 選項 C：程式檢查

如果以上都不適用，可能是：
- openpyxl 版本問題
- Python 版本兼容性問題
- Windows 檔案系統權限問題

---

## 📞 快速檢查清單

執行程式前，請檢查：

- [ ] 源檔案 (DEMO12_PM3BN0492-95 (1).xlsx) 可以正常開啟
- [ ] 目標檔案 (DX12A3_Runsheet_2026-Q2.xlsx) 可以正常開啟
- [ ] 兩個檔案都已在 Excel 中保存過
- [ ] 沒有在 Excel 中開著任何一個檔案
- [ ] 有備份的目標檔案副本
- [ ] 執行程式時網絡連接穩定（如果檔案在共享位置）

---

## 📊 臨時的工作流程

如果問題持續，使用這個臨時工作流程：

1. **備份目標檔案**
   ```
   複製 DX12A3_Runsheet_2026-Q2.xlsx 為 DX12A3_Runsheet_2026-Q2_TEMP.xlsx
   ```

2. **在 Excel 中開啟並清潔**
   ```
   開啟 DX12A3_Runsheet_2026-Q2_TEMP.xlsx
   按 Ctrl+S 強制保存
   關閉 Excel
   等待 10 秒
   ```

3. **執行程式**
   ```
   使用 DX12A3_Runsheet_2026-Q2_TEMP.xlsx 作為目標檔案
   ```

4. **驗證結果**
   ```
   在 Excel 中開啟結果檔案
   檢查 HI, HJ, HK, HL 列是否有資料
   確認沒有錯誤訊息
   ```

5. **如果成功，備份舊檔案並替換**
   ```
   保存舊的 DX12A3_Runsheet_2026-Q2.xlsx
   將 DX12A3_Runsheet_2026-Q2_TEMP.xlsx 改名為原名稱
   ```

---

## 版本更新

**最新版本已包含以下改進：**
- ✅ VBA 宏保存支持
- ✅ 明確的檔案關閉
- ✅ 備用保存方法
- ✅ 更好的錯誤訊息

**請確保運行最新版本的程式。**

---

有任何問題請參考上述指南或檢查程式狀態訊息。

