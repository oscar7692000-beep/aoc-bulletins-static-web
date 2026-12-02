@echo off
chcp 65001 >nul
title 116年起每月新增宣達一鍵匯入（Python 優先・只增不蓋）
cd /d "%~dp0"
echo ====================================================================
echo   法務部矯正署彰化監獄戒護業務查詢系統（第二版・純網頁版）
echo   116年起每月 Word (.doc/.docx) / 掃描公文 OCR 一鍵累加匯入
echo   ※ 絕不覆蓋 100-115年基礎資料及先前月份；同仁查詢端完全免Python ※
echo ====================================================================
echo.
where python >nul 2>&1
if errorlevel 1 (
  echo [提示] 本機未偵測到 Python，自動改用 Windows 內建 PowerShell 執行匯入...
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\update_static_month.ps1"
) else (
  python "%~dp0scripts\update_static_month.py"
)
echo.
pause
