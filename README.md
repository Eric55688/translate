# 論文繁中翻譯工具

將學術 PDF 逐頁送給視覺模型，產生繁體中文 Word、PDF 和數字校對清單。支援掃描頁、雙欄論文與圖內文字辨識。原圖依模型提供的範圍從 PDF 裁切，英文標示另附中文對照表，圖內文字保留原樣。表格轉為 Word 表格。參考文獻保留書目並要求模型附中文題名。

## Windows 免金鑰自動翻譯（建議）

1. 安裝 [Python 3.11 或更新版本](https://www.python.org/downloads/windows/)（勾選 Add Python to PATH）和 [Ollama](https://ollama.com/download/windows)。要同時輸出 PDF 請安裝 [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/)。沒有 LibreOffice 也會先存 Word。
2. [下載 ZIP](https://github.com/Eric55688/translate/archive/refs/heads/main.zip) 並完整解壓縮至可寫入的資料夾。啟動 Ollama，雙擊 start_local.cmd。首次需要網路安裝套件及下載 [Qwen3-VL 8B](https://ollama.com/library/qwen3-vl:8b)（約 6.2 GB）。
3. 按 1 試譯第一頁，選擇 PDF。在 output 內檢查結果，接著重新開啟同一啟動檔，按 2 選同一篇論文接續翻譯。
4. 安裝完成後可以離線重複使用。啟動檔強制使用本機模型，不會自動改用雲端。模型有可能漏字或裁錯圖，請檢查數據和圖說。

**想把模型放在 D 槽**，請在首次下載前從系統匣完全退出 Ollama，建立 D:\OllamaModels，在 Windows 搜尋「編輯您帳戶的環境變數」，新增使用者變數 OLLAMA_MODELS，值設為 D:\OllamaModels，重新啟動 Ollama。[官方說明](https://docs.ollama.com/faq)

在已安裝相依套件的終端機也可執行 `python paper.py article.pdf --local --end 1 --word-only`。若沒有指定 API 金鑰或服務網址，程式預設使用本機模型。使用 --local 可忽略先前的雲端設定。手動補頁時請沿用相同的 --local、--model 與 --glossary 設定。

## 選用雲端 API 的進階設定

安裝 Python 3.11 或更新版本，以及 [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/)（匯出 PDF 用）。從 GitHub 選 Code → Download ZIP，解壓縮後在含 paper.py 的資料夾開啟 PowerShell。

~~~powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
~~~

若使用其他版本，將 -3.11 改為已安裝的版本。使用雲端模式時，先在目前的 PowerShell 視窗輸入 API 金鑰。下列指令會遮蔽輸入。預設使用 OpenAI 的 gpt-4.1，可用 --model 改成帳號可用的視覺模型。

~~~powershell
$env:PAPER_API_KEY = [System.Net.NetworkCredential]::new('', (Read-Host 'API Key' -AsSecureString)).Password
.\.venv\Scripts\python.exe paper.py --end 1 --glossary glossary.txt
~~~

選擇 PDF 先試譯一頁。確認效果後執行下列指令，選取同一份 PDF 繼續翻完。也可以在 paper.py 後加入加引號的 PDF 路徑。

~~~powershell
.\.venv\Scripts\python.exe paper.py --glossary glossary.txt
Remove-Item Env:PAPER_API_KEY
~~~

雲端模式會把每頁影像及術語送往設定的 API，可能產生費用。僅處理允許上傳的文件。請勿把金鑰寫進程式或提交到 GitHub。沒有 LibreOffice 時請在命令末尾加 --word-only。Linux 建議安裝 Noto Sans CJK TC，無桌面環境請直接指定 PDF 路徑。

## 不用 API 金鑰的手動模式

以下假設已使用安裝好相依套件的 Python 環境。Windows 也可以把 python 換成上面的虛擬環境執行檔路徑。

1. 執行 `python paper.py article.pdf --prepare --start 1 --end 2`，在顯示的輸出目錄取得 prompt.txt 及兩張 JPG。此步只在本機處理。
2. 在自己選用的視覺模型中，逐頁提供提示詞和對應圖片。將每頁回覆的 JSON 物件以 UTF-8 存在圖片旁，例如 p0001.json、p0002.json。去掉 Markdown 程式碼圍欄。
3. 執行 `python paper.py article.pdf --render --start 1 --end 2`，由本機檔案匯出。缺頁時會停止，絕不在此模式呼叫 API。移除兩條命令的頁碼範圍即可處理全篇。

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

- output 下的子目錄由檔名、文件內容、提示詞、模型與服務位址決定。使用相同設定重跑會沿用已有 JSON。修改 glossary.txt 後會建立新的工作目錄。
- 人工修正個別 JSON 後用 --render 重排。若要重新翻譯一頁，先移走該頁 JSON，再執行自動模式。相同頁碼範圍的 Word 與 PDF 會被覆寫，請先另存手動編修的 Word。
- *.qa.json 會列出原文文字層中出現但譯文未找到的數字、待核對標記、圖表數量。頁碼也可能被標出。掃描件缺文字層時無法比對數字。此檢查無法判斷數值位置、符號及單位是否正確。
- 輸出按原文頁次重新排版。一頁可能展開為多頁。模型可能漏譯、裁錯圖框或誤讀公式，請對照原稿檢查跨頁段落、複雜表格、圖框與參考文獻。表格採矩形欄列，合併儲存格需手動整理。
- 要使用其他服務，將 PAPER_BASE_URL 設為支援 Chat Completions 與 Base64 圖片的 API 根路徑（如 http://localhost:1234/v1），並指定 --model。切換服務前清除原本的 PAPER_API_KEY，該變數會隨請求傳送給指定服務。非本機連線要求 HTTPS。

## 開發測試

執行 `python -m unittest -v`。測試使用臨時 PDF 和模擬 API，驗證逾時續跑、重用快取、圖表、數字提示及錯誤格式攔截，不會使用真實 API。模型翻譯品質需另外用實際文件確認。
