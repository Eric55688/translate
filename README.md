# 論文繁中翻譯工具

直接翻譯 Word（.docx、.doc）和 PDF，產生繁體中文 Word、PDF 和數字校對清單。支援掃描頁、雙欄論文與圖內文字辨識。原圖依模型提供的範圍從 PDF 裁切，英文標示另附中文對照表，圖內文字保留原樣。表格轉為 Word 表格。參考文獻保留書目並要求模型附中文題名。

## 輸入與輸出

- **Word (.docx)** 直接讀取文字，翻譯正文、標題、表格、頁首與頁尾。保留原圖，將可辨識的內嵌圖片標示對照附在文末。產生新的繁中.docx，原檔保持不變。段落內的粗體、斜體、上下標等格式會依標記回填。註腳與尾註編號會保留在前後文字之間。換行與頁數可能改變。公式與動態欄位保留，註腳、圖表物件及特殊圖形可能仍為原文。
- **舊版 Word (.doc)** 需安裝 LibreOffice，程式會先在暫存資料夾轉成 .docx。兩種 Word 輸入都無須轉成 PDF。
- **PDF** 按頁辨識文字和圖表並重排。頁碼區間選項僅適用 PDF。
- 安裝 LibreOffice 後會另存一份 PDF。若只需要 Word，可執行 `python paper.py "論文.docx" --local --word-only`。直接翻譯 .docx 並存成 Word 不需 LibreOffice。
- Word 依文字批次和圖片儲存進度。手動模式的 --prepare 會產生 text_0001.txt 等提示檔及圖片提示與 JPG，每個提示檔需配對同名 JSON。使用 --render 重新輸出，請保留每批文字的項數與順序。

## Windows 免金鑰自動翻譯（建議）

1. 安裝 [Python 3.11 或更新版本](https://www.python.org/downloads/windows/)（勾選 Add Python to PATH）和 [Ollama](https://ollama.com/download/windows)。要同時輸出 PDF 請安裝 [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/)。沒有 LibreOffice 也會先存 Word。
2. [下載 ZIP](https://github.com/Eric55688/translate/archive/refs/heads/main.zip) 並完整解壓縮至可寫入的資料夾。啟動 Ollama，雙擊 start_local.cmd。首次需要網路安裝套件及下載 [Qwen3-VL 8B](https://ollama.com/library/qwen3-vl:8b)（約 6.2 GB）。
3. 在選檔視窗選擇 Word 或 PDF 論文，程式會直接翻譯整篇。完成後會開啟 `output` 資料夾。
4. 安裝完成後可以離線重複使用。啟動檔強制使用本機模型，不會自動改用雲端。模型有可能漏字或裁錯圖，請檢查數據和圖說。

**想把模型放在 D 槽**，請在首次下載前從系統匣完全退出 Ollama，建立 D:\OllamaModels，在 Windows 搜尋「編輯您帳戶的環境變數」，新增使用者變數 OLLAMA_MODELS，值設為 D:\OllamaModels，重新啟動 Ollama。[官方說明](https://docs.ollama.com/faq)

在已安裝相依套件的終端機也可執行 `python paper.py article.pdf --local --glossary glossary.txt`。若沒有指定 API 金鑰或服務網址，程式預設使用本機模型。使用 --local 可忽略先前的雲端設定。手動補頁時請沿用相同的 --local、--model 與 --glossary 設定。

## 選用雲端 API 的進階設定

安裝 Python 3.11 或更新版本，以及 [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/)（匯出 PDF 用）。從 GitHub 選 Code → Download ZIP，解壓縮後在含 paper.py 的資料夾開啟 PowerShell。

~~~powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
~~~

若使用其他版本，將 -3.11 改為已安裝的版本。使用雲端模式時，先在目前的 PowerShell 視窗輸入 API 金鑰。下列指令會遮蔽輸入。預設使用 OpenAI 的 gpt-4.1，可用 --model 改成帳號可用的視覺模型。

~~~powershell
$env:PAPER_API_KEY = [System.Net.NetworkCredential]::new('', (Read-Host 'API Key' -AsSecureString)).Password
.\.venv\Scripts\python.exe paper.py --glossary glossary.txt
Remove-Item Env:PAPER_API_KEY
~~~

雲端模式會把 Word 文字及內嵌圖片或 PDF 頁面影像連同術語送往設定的 API，可能產生費用。僅處理允許上傳的文件。請勿把金鑰寫進程式或提交到 GitHub。沒有 LibreOffice 時請在命令末尾加 --word-only。Linux 建議安裝 Noto Sans CJK TC，無桌面環境請直接指定 PDF 路徑。

## PDF 手動模式

以下假設已使用安裝好相依套件的 Python 環境。Windows 也可以把 python 換成上面的虛擬環境執行檔路徑。

1. 執行 `python paper.py article.pdf --prepare`，在顯示的輸出目錄取得 prompt.txt 及每頁的 JPG。此步只在本機處理。
2. 在自己選用的視覺模型中，逐頁提供提示詞和對應圖片。將每頁回覆的 JSON 物件以 UTF-8 存在圖片旁，例如 p0001.json、p0002.json。去掉 Markdown 程式碼圍欄。
3. 執行 `python paper.py article.pdf --render`，由本機檔案匯出。缺頁時會停止，絕不在此模式呼叫 API。

每頁資料範例，圖框依左、上、右、下排列，整頁座標範圍為 0 到 1000。

~~~json
{"blocks":[
  {"heading":"1. 緒論"},
  {"text":"本研究比較不同進給率下的加工品質。"},
  {"table":[["項目","數值"],["進給率","300 mm/min"]]},
  {"figure":[110,320,890,680],"caption":"圖 1 加工示意圖","labels":[["Tool","刀具"]]}
]}
~~~

## 校對與續跑

- Word 翻譯用 `[[R1]]…[[/R1]]` 等標記區分不同樣式。手動翻譯時請保留每組標記和順序。若標記遺失、順序錯誤或數字片段異常，該段文字會合併至第一個樣式，粗體、引用上標或化學式下標可能失真。請在 `.qa.json` 搜尋 `format_fallback`，依 batch 和 item 找到對應 JSON 與項次，修好標記後用 --render 重排。
- 本版 Word 提示詞已更新，首次重跑會使用新工作目錄，舊譯稿仍保留。PDF 和 Word 都會在快取前修正常見 LaTeX 反斜線（例如 `\frac`），攔截 XML 不接受的控制字元並重試。自動模式發現無法解析或含非法字元的舊快取時會備份為 .invalid.json 並重譯該部分。--render 僅使用本機資料，快取無效時會提示檔名。

- output 下的子目錄由檔名、文件內容、提示詞、模型與服務位址決定。使用相同設定重跑會沿用已有 JSON。修改 glossary.txt 後會建立新的工作目錄。
- 人工修正個別 JSON 後用 --render 重排。若要重新翻譯一頁，先移走該頁 JSON，再執行自動模式。相同頁碼範圍的 Word 與 PDF 會被覆寫，請先另存手動編修的 Word。
- *.qa.json 會列出原文文字層中出現但譯文未找到的數字、待核對標記、圖表數量。頁碼也可能被標出。掃描件缺文字層時無法比對數字。此檢查無法判斷數值位置、符號及單位是否正確。
- PDF 輸出按原文頁次重新排版。一頁可能展開為多頁。模型可能漏譯、裁錯圖框或誤讀公式，請對照原稿檢查跨頁段落、複雜表格、圖框與參考文獻。表格採矩形欄列，合併儲存格需手動整理。
- 要使用其他服務，將 PAPER_BASE_URL 設為支援 Chat Completions 與 Base64 圖片的 API 根路徑（如 http://localhost:1234/v1），並指定 --model。切換服務前清除原本的 PAPER_API_KEY，該變數會隨請求傳送給指定服務。非本機連線要求 HTTPS。

## 開發測試

執行 `python -m unittest -v`。測試涵蓋 Word 格式還原、註腳位置、格式回退、公式跳脫、控制字元及快取修復。另使用臨時 PDF 和模擬 API，驗證逾時續跑、重用快取、圖表、數字提示及錯誤格式攔截，不會使用真實 API。模型翻譯品質需另外用實際文件確認。
