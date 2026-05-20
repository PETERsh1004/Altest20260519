@echo off
chcp 65001 >nul
echo ============================================================
echo   内控月末核对整车数据 - Web 服务
echo ============================================================
echo.
echo 启动服务中...
echo.

python -m uvicorn web_app:app --host 0.0.0.0 --port 8000

if errorlevel 1 (
    echo.
    echo 启动失败，请确认已安装依赖:
    echo   pip install -r requirements.txt
    pause
)
