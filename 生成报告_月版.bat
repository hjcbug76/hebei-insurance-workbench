@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo [月度版调试 v3.1] 10月主表 + 最新周表(11.9-15) + 平台运行 + 燃油家用车 + 分车型解压件
echo 自动生成：月度17章分析 + 最新周 x 上月跨期趋势对比
python run.py --input "学习素材_202610/IAHB_01-2026年10月车险承保情况统计-20261103115022882.xlsx" --extradata "学习素材_202610" --week "学习素材_202610/IAHB_01-最新周-11.9--11.15车险承保情况统计.xlsx" --outdir "output/月版含周调试"
echo.
echo 完成：output\月版含周调试\（桌面 HTML + 手机 HTML + Excel）
echo 换新月/周数据时：把新一期的月主表、最新周表、3类配套放进同一文件夹，
echo 改本 bat 的 --input / --week / --extradata 即可；也可省略 --week 让程序自动查找周表。
pause
