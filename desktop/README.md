# CIE 色度圖工具：Windows 免安裝版（exe）

`CIE色度圖工具.exe` 是單一執行檔，雙擊就能用：

- **不用安裝**、不寫入登錄檔、不需要系統管理員權限
- **不需要網路**：網頁和所有元件都包在 exe 裡，包括 Excel 輸出、巨集、規格書圖片辨識（OCR 引擎＋英文辨識資料）和字型
- 功能和線上版完全相同（同一份 `index.html` 產生）

## 運作方式

exe 在本機 `127.0.0.1` 開一個只有自己電腦連得到的小型網頁服務，再用 Windows 內建的 **Microsoft Edge** 以「應用程式視窗」開啟（沒有網址列，看起來像一般程式）。電腦上沒有 Edge 時改用 Chrome，兩個都沒有就用預設瀏覽器。

- 視窗全部關閉約 90 秒後，exe 會自行結束
- 程式已經在執行時再點一次 exe，只會多開一個視窗
- 設定（規格、顯示選項、取色紀錄）存在 Edge 裡，下次開啟會沿用
- 輸出的圖片和 Excel 會存到 Edge 的「下載」資料夾

## 第一次執行

從網路或電子郵件拿到的 exe，Windows 可能會擋：

1. 在 exe 上按右鍵 → **內容** → 勾選「**解除封鎖**」→ 確定
2. 如果出現「Windows 已保護您的電腦」，按「**其他資訊**」→「**仍要執行**」

（exe 沒有數位簽章，所以會出現這個提示。公司電腦如果連這一步都禁止，就需要請 IT 放行。）

## 重新產生 exe（開發用）

需要 Python 3（含 Pillow）、npm、Go 1.21 以上，在任何系統都能產生 Windows exe：

```
python3 desktop/build.py
```

輸出：`desktop/dist/CIE色度圖工具.exe`。腳本會：

1. 從 npm 下載第三方元件（快取在 `desktop/.cache`）：SheetJS、ExcelJS、JSZip、Tesseract.js（含 OCR 核心與英文資料）、Noto Sans TC、JetBrains Mono
2. 由根目錄的 `index.html` 產生 `desktop/web/`：把所有 CDN 網址改成 exe 內的檔案、拿掉 PWA／Service Worker、加上「視窗是否還開著」的連線
3. 用 `winres.py` 產生圖示／版本資訊／manifest，再 `go build`（Windows amd64、GUI 程式，不會出現主控台視窗）

網頁改版後重新執行一次即可。第三方元件的授權條款會一併放進 exe（`vendor/THIRD-PARTY-LICENSES.txt`）。

| 檔案 | 用途 |
|---|---|
| `main.go` | 本機網頁服務、單一執行個體、視窗全部關閉後結束 |
| `browser_windows.go` | 找 Edge／Chrome 並以應用程式視窗開啟、錯誤訊息框 |
| `browser_other.go` | 非 Windows 平台的替代實作（只供開發測試，印出網址） |
| `build.py` | 下載元件、產生離線網頁、編譯 |
| `winres.py` | 產生 exe 的圖示、版本資訊與 manifest（不需要外部工具） |
