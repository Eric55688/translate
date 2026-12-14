@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set "OLLAMA_HOST=127.0.0.1:11434"
set "PAPER_API_KEY="
set "PAPER_BASE_URL="
where ollama >nul 2>nul
if errorlevel 1 (
  echo 請先安裝 Ollama，啟動後再執行本檔案。
  start "" "https://ollama.com/download/windows"
  goto end
)
if not exist ".venv\Scripts\python.exe" (
  py -3.11 -m venv .venv || python -m venv .venv || goto pythonerror
)
set "PY=.venv\Scripts\python.exe"
"%PY%" -c "import sys;sys.exit(sys.version_info < (3,11))" || goto pythonerror
"%PY%" -c "import pymupdf,docx" 2>nul || "%PY%" -m pip install -r requirements.txt || goto end
ollama list >nul 2>nul
if errorlevel 1 (
  start "Ollama" /min ollama serve
  timeout /t 5 /nobreak >nul
)
ollama show qwen3-vl:8b >nul 2>nul
if errorlevel 1 (
  echo 首次下載視覺模型約 6.2 GB，完成後可離線翻譯。
  ollama pull qwen3-vl:8b || goto end
)
choice /c 12 /n /m "1 試譯第一頁   2 翻譯整篇   請按 1 或 2 "
if errorlevel 2 (
  "%PY%" paper.py --local --glossary glossary.txt
) else (
  "%PY%" paper.py --local --glossary glossary.txt --end 1
)
if exist output start "" "%CD%\output"
goto end
:pythonerror
echo 請先安裝 Python 3.11 或更新版本，安裝時勾選 Add Python to PATH。
:end
pause
