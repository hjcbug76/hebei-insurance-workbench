@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 车险理赔深入分析 - 双版本生成器（内部版 + 对外快照版）

echo.
echo  ============================================================
echo   车险理赔深入分析 · 双版本生成器
echo   内部版（上会用，含明细） + 对外快照版（只留结论）
echo  ============================================================
echo.
echo   1 = 快速重渲染两版（用现有中间数据 JSON，约几秒）
echo   2 = 全链重算 + 两版（源表变动 / 换期时用，约 1 分钟）
echo.
set /p MODE=  请选择 1 或 2（直接回车=1）:
if "%MODE%"=="" set MODE=1

set /p PERIOD=  期号 YYYYMM（直接回车=202610）:
if "%PERIOD%"=="" set PERIOD=202610

set PY=
where python >nul 2>&1 && set PY=python
if "%PY%"=="" if exist "C:\Program Files\clp-rpa\miniconda3\python.exe" set PY="C:\Program Files\clp-rpa\miniconda3\python.exe"
if "%PY%"=="" (
  echo   [错误] 未找到 Python，请先运行 安装依赖.bat
  pause
  exit /b 1
)

if "%MODE%"=="2" (
  %PY% build_claims_versions.py --full --period %PERIOD%
) else (
  %PY% build_claims_versions.py --period %PERIOD%
)
set RC=%ERRORLEVEL%

echo.
if "%RC%"=="0" (
  echo   [完成] 两版已同时生成并校验，目录：output\%PERIOD%\claims\
  start "" "output\%PERIOD%\claims"
) else (
  echo   [失败] 返回码 %RC%，请查看上方错误。
)
echo.
pause
