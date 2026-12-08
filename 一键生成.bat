@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 河北财险行业分析工作台 - 统一报告生成器

echo.
echo  ============================================================
echo    河北财险行业分析工作台 - 统一报告生成器
echo    承保 / 理赔 / 行业总览 / 县支 四模块 + 工作台
echo  ============================================================
echo.
echo   用法：把本期 7 类报表放进  数据\YYYYMM\  文件夹，
echo         （车险承保/最新周/平台运行/燃油家用/分车型 + 行协C1/C3）
echo         然后输入期号（如 202611）回车即可。
echo.
echo   当前已有的期：
for /d %%D in ("数据\20*") do echo     - %%~nxD
echo.

set /p PERIOD=  请输入期号 YYYYMM（直接回车用 202610 样例）: 
if "%PERIOD%"=="" set PERIOD=202610

if not exist "数据\%PERIOD%" (
  echo.
  echo   [错误] 找不到目录：数据\%PERIOD%
  echo   请先把本期数据放进去，或检查期号是否输对。
  echo.
  pause
  exit /b 1
)

echo.
echo   正在生成 %PERIOD% 期的全套报告，请稍候（约 1.5 分钟）...
echo.

set PY=
where python >nul 2>&1 && set PY=python
if "%PY%"=="" if exist "C:\Program Files\clp-rpa\miniconda3\python.exe" set PY="C:\Program Files\clp-rpa\miniconda3\python.exe"
if "%PY%"=="" (
  echo   [错误] 未找到 Python，请先运行 安装依赖.bat
  pause
  exit /b 1
)

%PY% generate_all.py --period %PERIOD%
set RC=%ERRORLEVEL%

echo.
if "%RC%"=="0" (
  echo   [完成] 报告已生成到：output\%PERIOD%\
  echo     underwriting\  承保：桌面版 + 手机版 + Excel
  echo     claims\        理赔：桌面版 + 手机版 + Excel
  echo     branch\c1\     地市三险：省+地市对比 + 安责险/非车险专题
  echo     branch\c3\     县支分析：县支市场竞争 Excel + HTML
  echo     工作台.html    四模块入口（防拷贝）+ 工作台_明文版.html
  start "" "output\%PERIOD%"
) else (
  echo   [注意] 有部分链生成失败（返回码 %RC%），请查看上方日志。
)
echo.
pause
