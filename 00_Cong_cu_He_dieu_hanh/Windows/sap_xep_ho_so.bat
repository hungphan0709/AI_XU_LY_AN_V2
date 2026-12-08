@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul
cd /d "%~dp0..\.."

echo ========================================================================
echo   SAP XEP ^& DANH SO THU TU HO SO DAU VAO (02_Ho_so)
echo   (Ngay tao gan nhat xep tren dau: 01_, 02_, 03_...)
echo ========================================================================
echo.

powershell -NoProfile -ExecutionPolicy Bypass -Command "& { $targetDir = Join-Path (Get-Location) '02_Ho_so'; if (-not (Test-Path -LiteralPath $targetDir)) { Write-Host 'Khong tim thay thu muc 02_Ho_so'; exit 1 }; $items = Get-ChildItem -LiteralPath $targetDir | Sort-Object CreationTime -Descending; if ($items.Count -eq 0) { Write-Host 'Thu muc 02_Ho_so dang trong'; exit 0 }; $pad = if ($items.Count -ge 100) { 3 } else { 2 }; $list = @(); $i = 1; foreach ($item in $items) { $clean = $item.Name -replace '^\d+_', ''; $desired = ('{0:D' + $pad + '}_{1}') -f $i, $clean; $tmpLeaf = '.__tmp_' + [System.Guid]::NewGuid().ToString('N') + '_' + $clean; $list += [PSCustomObject]@{ Item = $item; Desired = $desired; TmpLeaf = $tmpLeaf }; $i++ }; foreach ($x in $list) { if ($x.Item.Name -ne $x.Desired) { Rename-Item -LiteralPath $x.Item.FullName -NewName $x.TmpLeaf -Force } }; foreach ($x in $list) { $tmpFullPath = Join-Path $targetDir $x.TmpLeaf; $finalFullPath = Join-Path $targetDir $x.Desired; if (Test-Path -LiteralPath $tmpFullPath) { Rename-Item -LiteralPath $tmpFullPath -NewName $x.Desired -Force } }; Write-Host 'Danh sach ho so sau khi sap xep:'; Get-ChildItem -LiteralPath $targetDir | Sort-Object Name | ForEach-Object { $num = if ($_.Name.Length -ge 2) { $_.Name.Substring(0,2) } else { '--' }; Write-Host ('  [' + $num + '] ' + $_.Name + ' (Ngay tao: ' + $_.CreationTime.ToString('dd/MM/yyyy HH:mm:ss') + ')') } }"

echo.
echo ========================================================================
echo   [HOAN TAT] Da sap xep va danh so thu tu xong thu muc 02_Ho_so!
echo ========================================================================
if /I "%~1" neq "--no-pause" pause
