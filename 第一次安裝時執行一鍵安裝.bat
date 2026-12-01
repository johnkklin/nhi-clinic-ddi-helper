@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion
cd /d "%~dp0"

echo ============================================================================
echo   健保雲端肝腎警示・過敏史・DDI 助手 — 一鍵安裝與初始化
echo ============================================================================
echo.

set "PY32_CMD="

where py >nul 2>nul
if !errorlevel!==0 (
    py -3.13-32 -c "import struct, sys; sys.exit(0 if struct.calcsize('P')*8==32 else 1)" >nul 2>nul
    if !errorlevel!==0 (
        set "PY32_CMD=py -3.13-32"
    ) else (
        for %%V in (-3.12-32 -3.11-32 -3.10-32 -3-32) do (
            if "!PY32_CMD!"=="" (
                py %%V -c "import struct, sys; sys.exit(0 if struct.calcsize('P')*8==32 else 1)" >nul 2>nul
                if !errorlevel!==0 set "PY32_CMD=py %%V"
            )
        )
    )
)

if "!PY32_CMD!"=="" (
    for %%P in (
        "%LocalAppData%\Programs\Python\Python313-32\python.exe"
        "%LocalAppData%\Programs\Python\Python312-32\python.exe"
        "%ProgramFiles(x86)%\Python313-32\python.exe"
        "%ProgramFiles(x86)%\Python312-32\python.exe"
    ) do (
        if "!PY32_CMD!"=="" if exist "%%~P" (
            "%%~P" -c "import struct, sys; sys.exit(0 if struct.calcsize('P')*8==32 else 1)" >nul 2>nul
            if !errorlevel!==0 set "PY32_CMD=\"%%~P\""
        )
    )
)

if "!PY32_CMD!"=="" (
    echo [提醒] 尚未偵測到「32 位元」Python！
    echo 健保讀卡控制元件（CSHIS.dll）僅支援 32 位元程式，請注意：
    echo   1. 下載安裝檔時，請選「Windows installer (32-bit)」。
    echo   2. 執行安裝檔時可直接按 Install Now（建議不勾選 Add python.exe to PATH 以免影響原有 64-bit 環境）。
    echo.
    set /p "OPEN_DL=要現在幫您打開 Python 下載網頁嗎？(Y/N，預設 Y): "
    if /i not "!OPEN_DL!"=="N" (
        start "" "https://www.python.org/downloads/windows/"
    )
    echo.
    echo 請安裝完成 32 位元 Python 後，再回來雙擊本檔案一次。
    pause
    exit /b 1
)

echo [1/3] 已偵測到 32 位元 Python: !PY32_CMD!
echo.

echo [2/3] 正在安裝必要套件（requests, pywin32）...
call !PY32_CMD! -m pip install --upgrade pip >nul 2>nul
call !PY32_CMD! -m pip install requests pywin32
if !errorlevel! neq 0 (
    echo.
    echo [錯誤] 套件安裝未完全成功，請檢查網路連線或以系統管理員身分重試。
    pause
    exit /b 1
)
echo 套件安裝完成！
echo.

echo [3/3] 正在產生 Edge / Chrome 瀏覽器外掛資料夾（nhi_cloud_lab_ext）...
if exist "build_browser_ext.py" (
    call !PY32_CMD! build_browser_ext.py
    if !errorlevel! neq 0 (
        echo [錯誤] 產生外掛資料夾時發生問題。
        pause
        exit /b 1
    )
) else (
    echo [錯誤] 找不到 build_browser_ext.py，請確認所有檔案都在同一個資料夾內。
    pause
    exit /b 1
)

echo.
echo ============================================================================
echo   初始化完成！接著只要做 1 次「瀏覽器載入外掛」即可開始使用：
echo.
echo   1. 打開 Edge 瀏覽器，在網址列輸入：  edge://extensions
echo   2. 打開「開發人員模式」（視窗建議最大化）。
echo   3. 點擊「載入未封裝項目」，選擇本資料夾內的：
echo        %~dp0nhi_cloud_lab_ext
echo   4. 日後每天早上看診，只要雙擊「啟動健保雲端助手.bat」即可！
echo ============================================================================
echo.
pause