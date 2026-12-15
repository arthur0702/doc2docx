# doc2docx

把舊版 Word 文件（`.doc`）轉換成 `.docx`，支援單一檔案與整個資料夾批次轉換。

提供圖形介面與命令列兩種用法。轉檔優先交給本機安裝的 Microsoft Word 處理，以保留原本的內容與版面；沒有 Word 時可改用 LibreOffice。

![圖形介面](docs/screenshot.png)

> **目前狀態**：Microsoft Word 引擎已在 Windows 上實測，LibreOffice 引擎已在 Linux 上實測。詳見[測試狀態](#測試狀態)。
>
> 本專案的程式碼與文件由 AI 產生，詳見 [AI 產生聲明](#ai-產生聲明)。
>
> 授權：[MIT](LICENSE)。

---

## 目錄

- [功能](#功能)
- [需求](#需求)
- [安裝與啟動](#安裝與啟動)
- [圖形介面](#圖形介面)
- [命令列](#命令列)
- [轉換引擎](#轉換引擎)
- [轉檔後比對](#轉檔後比對)
- [專案結構](#專案結構)
- [測試狀態](#測試狀態)
- [已知限制](#已知限制)
- [AI 產生聲明](#ai-產生聲明)
- [授權](#授權)

---

## 功能

- **單檔或批次**：可選多個檔案或整個資料夾，包含子資料夾時會保留目錄結構。
- **轉檔後比對**：重新開啟新舊兩個檔案比對內容，有差異的檔案會標示「需人工確認」。
- **不動原始檔**：`.doc` 不會被修改。
- **不破壞既有檔案**：已存在的 `.docx` 預設略過；選擇覆寫時，轉換失敗也會保留舊檔。
- **批次不中斷**：單一檔案失敗時，記下原因並繼續處理下一個。
- **巨集提醒**：偵測到 VBA 巨集時會提醒，因為 `.docx` 無法存放巨集。

## 需求

- [Python](https://www.python.org/downloads/) 3.8 以上。圖形介面需要 tkinter，Windows 官方安裝程式預設已包含。
- 下列任一項：
  - **Microsoft Word 2010 以上**（Windows，建議），另需 `pywin32` 套件；
  - **[LibreOffice](https://www.libreoffice.org/)**（Windows、macOS、Linux）。

## 安裝與啟動

1. 按頁面上的「Code」→「Download ZIP」，下載後**解壓縮**；或用 `git clone` 取得。
2. 雙擊 `doc2docx.bat`。

`doc2docx.bat` 會檢查 Python，缺少 `pywin32` 時詢問是否安裝，接著開啟圖形介面。也可以自己安裝：

```bash
pip install pywin32
```

macOS 與 Linux 請直接執行圖形介面：

```bash
python3 doc2docx_gui.py
```

## 圖形介面

1. 按「加入檔案…」或「加入資料夾…」。需要子資料夾時，先勾選「加入資料夾時包含子資料夾」。
2. 確認輸出資料夾，預設是程式所在的資料夾。
3. 按「開始轉換」。

其他操作：

| 操作 | 說明 |
|---|---|
| 把檔案或資料夾拖到 `doc2docx.bat` 圖示上 | 開啟介面並加入這些項目（不支援拖進視窗內） |
| 點選清單中的一列 | 在下方顯示完整說明 |
| 雙擊已轉換的一列 | 開啟產生的 `.docx` |
| Delete | 從清單移除選取的項目，不會刪除檔案 |
| 停止 | 完成目前的檔案後停止 |

不同資料夾的同名檔案會自動編號，例如 `報告.docx`、`報告_2.docx`。

## 命令列

```bash
python doc2docx.py 報告.doc                       # 輸出到目前路徑
python doc2docx.py 報告.doc -o D:\out             # 指定輸出資料夾
python doc2docx.py 報告.doc -o D:\out\新名稱.docx  # 指定輸出檔名
python doc2docx.py D:\舊文件 -o D:\out            # 批次轉換資料夾
python doc2docx.py D:\舊文件 -o D:\out -r         # 包含子資料夾
```

| 選項 | 說明 |
|---|---|
| `-o`, `--output` | 輸出資料夾；輸入為單檔時也可指定 `.docx` 檔名。預設為目前路徑 |
| `-r`, `--recursive` | 批次時包含子資料夾 |
| `--overwrite` | 覆寫已存在的 `.docx`，預設略過 |
| `--engine {auto,word,libreoffice}` | 轉換引擎，預設 `auto` |
| `--no-verify` | 不做轉檔後比對，速度較快 |

結束代碼：`0` 全部成功或略過，`1` 有檔案轉換失敗，`2` 參數或環境錯誤。

## 轉換引擎

| 引擎 | 平台 | 說明 |
|---|---|---|
| `word` | Windows | 由 Word 開啟並另存，保留文件原本的相容模式，避免套用新版排版規則。轉出的檔案可能顯示「相容模式」，屬正常現象 |
| `libreoffice` | Windows、macOS、Linux | 分頁、字型與浮動圖形可能和 Word 有差異 |

`auto` 會先嘗試 Word，無法使用時改用 LibreOffice 並顯示提醒。重視版面時，請指定 `word`，讓程式在找不到 Word 時直接報錯，而不是改用 LibreOffice。

## 轉檔後比對

| 引擎 | 比對內容 |
|---|---|
| `word` | 文字（含頁首頁尾、文字方塊、註腳、註解），以及頁數、表格、圖片、浮動圖形、註解、追蹤修訂、節、書籤等數量 |
| `libreoffice` | 只比對本文文字 |

「比對一致」不代表版面完全相同：字型替換或圖形位移無法偵測，重要文件請人工抽查，並保留原始 `.doc`。

## 專案結構

```
doc2docx.bat         Windows 啟動檔：檢查環境並開啟圖形介面
doc2docx_gui.py      圖形介面（tkinter）
doc2docx.py          轉換核心與命令列介面
docs/screenshot.png  介面截圖（Linux 環境，Windows 外觀略有不同）
```

## 測試狀態

| 項目 | 狀態 |
|---|---|
| LibreOffice 引擎：中文、表格、圖片、頁首頁尾、相對連結、損毀檔 | 已在 Linux 實際轉檔測試 |
| 圖形介面：加入、轉換、略過、覆寫、停止、關閉 | 已在 Linux 測試 |
| `doc2docx.bat`：啟動、自動安裝 `pywin32` | 已在 Windows 實測（2026-12-15） |
| `doc2docx.bat`：中文與空白路徑、找不到 Python | 已在 Wine 測試 |
| Microsoft Word 引擎：由圖形介面轉檔 | 已在 Windows 實測（2026-12-15） |
| Microsoft Word 引擎：密碼保護、Word 中途當掉 | 只以模擬物件驗證流程 |

Windows 實測由專案擁有者進行，並未涵蓋所有文件類型。第一次使用請先試轉幾份有代表性的文件，確認結果後再處理整批。

## 已知限制

- 無法保證所有文件 100% 不失真，結果取決於所用的引擎與文件內容。
- `.docx` 無法存放 VBA 巨集。需要保留巨集的文件，請在 Word 另存為 `.docm`。
- 有密碼保護的文件會轉換失敗，請先解除密碼。

## AI 產生聲明

本專案的程式碼與文件（包括本 README）由 AI 程式助理 **Claude（Anthropic）** 依專案擁有者的需求產生。程式與文件可能有錯誤或遺漏，請自行審閱後再使用。

## 授權

以 [MIT 授權](LICENSE) 釋出。Microsoft Word、LibreOffice 與 pywin32 不包含在本專案中，各依其授權條款使用。
