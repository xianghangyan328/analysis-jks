@echo off
chcp 65001 >nul
title AI Analysis 业务门户
cd /d "C:\Users\admin\CodeBuddy\AI Analysis\Publish Web"

echo ============================================
echo    AI Analysis 业务门户
echo    端口: 8501 (默认)
echo    访问: http://localhost:8501
echo ============================================
echo.
echo 按 Ctrl+C 关闭服务
echo.

python -m streamlit run app.py --server.port 8501 --server.headless true
pause
