@echo off
chcp 65001 >nul
cd /d %~dp0

if exist .env (
  for /f "usebackq eol=# tokens=1,* delims==" %%a in (".env") do set %%a=%%b
)

if not exist venv (
  echo ^>^>^> 创建虚拟环境...
  python -m venv venv
)
call venv\Scripts\activate

echo ^>^>^> 安装依赖...
pip install -r requirements.txt -q

echo.
echo ================================================
echo   服务启动：http://localhost:8000
echo   健康检查：http://localhost:8000/health
echo ================================================
echo.
uvicorn main:app --host 127.0.0.1 --port 8000