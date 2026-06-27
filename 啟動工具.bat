@echo off
title BOM 電容需求統計工具
echo 正在啟動電容需求統計工具服動...
echo 請稍候，系統將自動開啟瀏覽器頁面。
timeout /t 2 >nul
start http://127.0.0.1:5000
python app.py
pause
