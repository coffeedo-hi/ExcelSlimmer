# EXCEL減肥壓縮工具 ver1.0 (ExcelSlimmer)

專為 Windows 10 設計的 C# WinForms 桌面工具，用於安全壓縮與減肥日益龐大的 Excel（`.xlsx` / `.xlsm`）檔案，**不破壞或覆蓋原始檔案**。

## 主要功能

- **直覺圖形介面**：支援點擊「瀏覽...」或直接拖曳 `.xlsx` / `.xlsm` 檔案進入視窗。
- **安全另存新檔**：自動於原資料夾另存為 `原檔名_compressed.xlsx`（若檔名重複則自動加上時間戳記），絕不覆蓋原檔；若壓縮後未更小則保留原結構。
- **多重減肥機制**：
  - 清理工作表尾端多餘空白列與空白儲存格（自動保護合併儲存格與公式）。
  - 依目標解析度（`150 ppi` / `96 ppi` / `220 ppi`）智慧縮放內嵌圖片。
  - 自動偵測無透明背景之 PNG 並轉為 JPEG 壓縮（透明 PNG 保持原格式不變）。
  - 刪除圖片已裁剪的隱藏邊緣區域（`<a:srcRect>` 實體裁切）。
  - 移除可自動重建的運算快取 `xl/calcChain.xml`。
  - 移除 XML 冗餘空白並以最高壓縮率重新打包。
- **即時執行狀況與完整 LOG**：顯示執行成功／失敗、減肥大小與百分比、各項處理明細，並自動記錄每日 LOG（`Logs\ExcelSlimmer_YYYYMMDD.log`，無寫入權限時自動備援至 `%LocalAppData%\ExcelSlimmer\Logs`）。
- **內建安全防護**：ZIP 炸彈解壓上限（單檔 200 MB / 總計 1 GB）、停用 XML DTD (防 XXE)、圖片異常尺寸上限、GUID 獨占暫存檔。

## 建置方式

於 Windows 10 環境直接執行 `build.bat`（使用系統內建 .NET Framework 4.8 `csc.exe`，無需額外安裝 SDK）：

```bat
build.bat
```

編譯完成後執行 `bin\ExcelSlimmer.exe` 即可使用。
