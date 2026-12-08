@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo [周版调试] 使用 input\车险承保样例.xlsx（周数据，6 张 sheet 内嵌燃油车）
python run.py --input "input/车险承保样例.xlsx" --outdir "output/周版调试"
echo.
echo Report generated in output\周版调试\ (desktop HTML + mobile HTML + Excel).
echo 月度调试请用 生成报告_月版.bat；Web 界面无需切换，上传什么数据自动识别什么版本。
pause
