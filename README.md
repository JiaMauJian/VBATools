# VBATools — VBA 模組匯出 / 匯入工具

用 VS Code 編輯 VBA 程式碼，搭配 Git 做版本控制。

---

## 第一次設定

### 1. 信任 VBA 專案物件模型
> Excel → 檔案 → 選項 → 信任中心 → 信任中心設定
> → 巨集設定 → 勾選「信任對 VBA 專案物件模型的存取」

### 2. 建立 VBATools 工具活頁簿
1. 開新的 Excel 活頁簿，另存為 `VBATools.xlsm`
2. 開 VBE（`Alt + F11`）
3. 檔案 → 匯入檔案 → 選 `VBATools.bas`
4. 在工作表插入三個按鈕，分別指派：
   - `ExportAllModules`（匯出全部）
   - `ImportAllModules`（匯入全部）
   - `ImportSelectedModule`（匯入單一模組）

### 3. VS Code 安裝 VBA 語法高亮
擴充功能搜尋 `VBA`，安裝任一套件即可。

### 4. 初始化 Git
```powershell
cd "專案資料夾路徑"
git init
git add src/ .gitignore
git commit -m "init: 初始模組匯出"
```

---

## 日常操作流程

```
1. 點選目標活頁簿視窗（讓它成為作用中視窗）
2. 執行「匯出全部」→ 產生 / 更新 src/ 資料夾
3. 用 VS Code 開 src/ 資料夾，編輯 .bas / .cls 檔
4. 執行「匯入全部」或「匯入單一模組」→ 程式碼載回 Excel
5. 在 Excel 測試功能
6. git add src/ && git commit -m "說明改了什麼"
```

---

## 三個巨集說明

| 巨集 | 功能 |
|------|------|
| `ExportAllModules` | 把作用中活頁簿所有 VBA 模組匯出到同層的 `src/` 資料夾 |
| `ImportAllModules` | 把 `src/` 資料夾裡所有模組匯入作用中活頁簿（同名覆蓋） |
| `ImportSelectedModule` | 跳出檔案選擇器，只匯入你選的單一模組 |

---

## 注意事項

- 執行任何巨集前，請先**點選目標活頁簿視窗**，確保它是作用中視窗
- 目標活頁簿必須**先儲存**（有路徑），巨集才能判斷 src/ 位置
- 舊版 `.xls` 格式需另存為 `.xlsm` 才能儲存巨集
- 若看到「受保護的檢視」，先點「啟用編輯」再執行

---

## 檔案結構

```
專案資料夾/
├── src/                  ← Git 追蹤這裡
│   ├── Module1.bas
│   ├── ThisWorkbook.cls
│   └── Sheet1.cls
├── .gitignore            ← 忽略 Excel 二進位檔
├── VBATools.bas          ← 工具原始碼
└── README.md
```

`.gitignore` 已設定忽略所有 Excel 二進位檔（`.xls` / `.xlsm` / `.xlsx`），Git 只追蹤 `src/` 裡的純文字程式碼。
