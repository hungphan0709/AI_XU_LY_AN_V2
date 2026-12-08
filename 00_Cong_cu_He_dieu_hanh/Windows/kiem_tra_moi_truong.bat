@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul
cd /d "%~dp0..\.."

set "NO_PAUSE=0"
if /I "%~1"=="--no-pause" set "NO_PAUSE=1"

set "NEED_RESTART_IDE=0"
set "PYTHON_EXE="
set "PYTHON_DIR="
set "HAS_ERROR=0"

echo ========================================================================
echo   CAI DAT ^& KIEM TRA MOI TRUONG TU DONG - HE THONG XU LY AN TANDTC
echo   (Ho tro may Windows moi tinh - Tu dong quet ^& cai dat cong cu thieu)
echo ========================================================================
echo.

:: ========================================================================
:: BUOC 1/5: KIEM TRA & CAI DAT GIT (DE DONG BO DU AN GIUA CAC MAY)
:: ========================================================================
echo [BUOC 1/5] Kiem tra Git for Windows...
where git >nul 2>&1
if %errorlevel% equ 0 (
    for /f "delims=" %%v in ('git --version 2^>nul') do echo   [OK] Da co san: %%v
    goto :STEP2_PYTHON
)
for %%G in (
    "%ProgramFiles%\Git\cmd\git.exe"
    "%LOCALAPPDATA%\Programs\Git\cmd\git.exe"
    "%ProgramFiles(x86)%\Git\cmd\git.exe"
) do (
    if exist %%~G (
        echo   [OK] Da co Git tai %%~G
        goto :STEP2_PYTHON
    )
)

echo   [THIEU] May chua cai Git. Dang thu cai dat tu dong qua winget...
where winget >nul 2>&1
if %errorlevel% equ 0 (
    winget install --id Git.Git -e --source winget --accept-package-agreements --accept-source-agreements --silent
    if !errorlevel! equ 0 (
        echo   [THANH CONG] Da cai xong Git for Windows!
        set "NEED_RESTART_IDE=1"
    ) else (
        echo   [CANH BAO] Khong the tu cai Git qua winget. Neu can dung git pull, tai tai: https://git-scm.com/download/win
    )
) else (
    echo   [CANH BAO] May khong co winget. Neu can dung git pull, tai Git tai: https://git-scm.com/download/win
)

:: ========================================================================
:: BUOC 2/5: KIEM TRA & CAI DAT PYTHON 3.12 CHINH THUC TU PYTHON.ORG
:: (Loc bo ban Microsoft Store WindowsApps de tranh loi bi chan trong Sandbox)
:: ========================================================================
:STEP2_PYTHON
echo.
echo [BUOC 2/5] Kiem tra Python chinh thuc (tu python.org, khong dung WindowsApps)...

for %%P in (
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python310\python.exe"
    "%ProgramFiles%\Python312\python.exe"
    "%ProgramFiles%\Python313\python.exe"
    "%ProgramFiles%\Python311\python.exe"
) do (
    if not defined PYTHON_EXE (
        if exist %%~P (
            set "PYTHON_EXE=%%~P"
            set "PYTHON_DIR=%%~dpP"
        )
    )
)

if not defined PYTHON_EXE (
    for /f "delims=" %%W in ('where python 2^>nul') do (
        echo %%W | findstr /I "WindowsApps" >nul
        if errorlevel 1 (
            if not defined PYTHON_EXE (
                if exist "%%W" (
                    set "PYTHON_EXE=%%W"
                    set "PYTHON_DIR=%%~dpW"
                )
            )
        )
    )
)

if defined PYTHON_EXE (
    if "!PYTHON_DIR:~-1!"=="\" set "PYTHON_DIR=!PYTHON_DIR:~0,-1!"
    for /f "delims=" %%v in ('"!PYTHON_EXE!" --version 2^>nul') do echo   [OK] Da co Python chinh thuc: %%v ^(!PYTHON_EXE!^)
    goto :STEP3_PATH
)

echo   [THIEU] Chua co Python chinh thuc ^(hoac chi co ban Microsoft Store WindowsApps^).
echo   Dang tai va cai dat Python 3.12.10 chinh thuc tu python.org ^(vui long cho 30-60 giay^)...

powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; $url='https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe'; $out=Join-Path $env:TEMP 'python-3.12.10-amd64.exe'; Write-Host '   -> Dang tai bo cai tu python.org...'; Invoke-WebRequest -Uri $url -OutFile $out; Write-Host '   -> Dang cai dat am tham...'; $p=Start-Process -FilePath $out -ArgumentList '/quiet','InstallAllUsers=0','PrependPath=1','Include_pip=1','Include_test=0','SimpleInstall=1' -Wait -PassThru; Remove-Item $out -Force -ErrorAction SilentlyContinue; if ($p.ExitCode -ne 0) { exit $p.ExitCode }"

if %errorlevel% neq 0 (
    echo   [LOI] Khong the tai hoac cai dat Python 3.12.10. Vui long kiem tra ket noi mang hoac tai thu cong tai https://www.python.org/downloads/
    set "HAS_ERROR=1"
    goto :FINISH
)

set "PYTHON_DIR=%LOCALAPPDATA%\Programs\Python\Python312"
set "PYTHON_EXE=%PYTHON_DIR%\python.exe"
if not exist "%PYTHON_EXE%" (
    echo   [LOI] Khong tim thay %PYTHON_EXE% sau khi cai dat.
    set "HAS_ERROR=1"
    goto :FINISH
)

set "NEED_RESTART_IDE=1"
for /f "delims=" %%v in ('"%PYTHON_EXE%" --version 2^>nul') do echo   [THANH CONG] Da cai xong: %%v ^(%PYTHON_EXE%^)

:: ========================================================================
:: BUOC 3/5: DUA PYTHON CHINH THUC LEN DAU BIEN MOI TRUONG USER PATH
:: ========================================================================
:STEP3_PATH
echo.
echo [BUOC 3/5] Kiem tra thu tu uu tien PATH ^(tranh xung dot WindowsApps^)...

powershell -NoProfile -ExecutionPolicy Bypass -Command "$pyDir = $env:PYTHON_DIR.TrimEnd('\'); $pyScripts = Join-Path $pyDir 'Scripts'; $uPath = [Environment]::GetEnvironmentVariable('Path', 'User'); if (-not $uPath) { $uPath = '' }; $parts = ($uPath -split ';') | Where-Object { $_ -and $_.Trim() -ne '' }; $first = if ($parts.Count -ge 1) { $parts[0].Trim().TrimEnd('\') } else { '' }; $second = if ($parts.Count -ge 2) { $parts[1].Trim().TrimEnd('\') } else { '' }; if ($first -ieq $pyDir -and $second -ieq $pyScripts) { Write-Host '   [OK] Python chinh thuc da nam o dau User PATH.'; exit 0 }; $clean = $parts | Where-Object { $p = $_.Trim().TrimEnd('\'); ($p -ine $pyDir) -and ($p -ine $pyScripts) }; $newPath = (@($pyDir, $pyScripts) + @($clean)) -join ';'; [Environment]::SetEnvironmentVariable('Path', $newPath, 'User'); Write-Host '   [DA CAP NHAT] Da dua Python chinh thuc len dau User PATH.'; exit 2"

if %errorlevel% equ 2 set "NEED_RESTART_IDE=1"

:: ========================================================================
:: BUOC 4/5: KIEM TRA & CAI DAT TOAN BO THU VIEN PYTHON (REQUIREMENTS.TXT)
:: ========================================================================
:STEP4_LIBS
echo.
echo [BUOC 4/5] Kiem tra va cai dat thu vien Python ^(python-docx, pymupdf, openpyxl^)...

"%PYTHON_EXE%" -c "import docx, pymupdf, openpyxl; print('   [OK] Du 3 thu vien cot loi: python-docx, pymupdf, openpyxl')" 2>nul
if %errorlevel% equ 0 goto :STEP5_VERIFY

echo   [THIEU] Dang nang cap pip va cai dat thu vien tu requirements.txt...
"%PYTHON_EXE%" -m pip install --upgrade pip -q
if exist "requirements.txt" (
    "%PYTHON_EXE%" -m pip install -r requirements.txt
) else (
    "%PYTHON_EXE%" -m pip install "python-docx>=1.1.0" "pymupdf>=1.24.0" "openpyxl>=3.1.0"
)

if %errorlevel% neq 0 (
    echo   [LOI] Cai dat thu vien that bai. Vui long kiem tra ket noi mang.
    set "HAS_ERROR=1"
    goto :FINISH
)

"%PYTHON_EXE%" -c "import docx, pymupdf, openpyxl; print('   [THANH CONG] Da cai du: python-docx, pymupdf, openpyxl')"
if %errorlevel% neq 0 (
    echo   [LOI] Van chua nap duoc thu vien sau khi cai dat.
    set "HAS_ERROR=1"
    goto :FINISH
)

:: ========================================================================
:: BUOC 5/5: TAO THU MUC LAM VIEC & KIEM DINH TOAN VEN HE THONG
:: ========================================================================
:STEP5_VERIFY
echo.
echo [BUOC 5/5] Khoi tao thu muc lam viec ^& chay kiem dinh he thong ^(verify_system.py^)...

if not exist "02_Ho_so" mkdir "02_Ho_so"
if not exist "03_Ket_qua_Xu_ly" mkdir "03_Ket_qua_Xu_ly"
if not exist "01_Flow_Xu_Ly_Don\scripts\.temp" mkdir "01_Flow_Xu_Ly_Don\scripts\.temp"

if exist "01_Flow_Xu_Ly_Don\scripts\verify_system.py" (
    "%PYTHON_EXE%" 01_Flow_Xu_Ly_Don\scripts\verify_system.py
    if !errorlevel! neq 0 (
        echo   [CANH BAO] verify_system.py bao co muc can kiem tra o tren.
        set "HAS_ERROR=1"
    )
) else (
    echo   [CANH BAO] Khong tim thay 01_Flow_Xu_Ly_Don\scripts\verify_system.py
)

:FINISH
echo.
echo ========================================================================
if "%HAS_ERROR%"=="0" (
    echo   [HOAN TAT 100%%] MOI TRUONG DA SAN SANG DE PHAN TICH HO SO ^& XUAT FILE.
    if "%NEED_RESTART_IDE%"=="1" (
        echo   [LUU Y] Vui long DONG VA MO LAI Antigravity 1 lan de nhan PATH moi.
    )
) else (
    echo   [CO LOI] Vui long xem dong bao [LOI] o tren hoac gui anh man hinh de ho tro.
)
echo ========================================================================
if "%NO_PAUSE%"=="0" pause
exit /b %HAS_ERROR%
