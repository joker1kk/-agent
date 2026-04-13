@echo off
setlocal EnableDelayedExpansion

cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] .venv\Scripts\python.exe 不存在，请先创建虚拟环境。
    pause
    exit /b 1
)

for %%V in (HTTP_PROXY HTTPS_PROXY ALL_PROXY GIT_HTTP_PROXY GIT_HTTPS_PROXY) do (
    if /I "!%%V!"=="http://127.0.0.1:9" set "%%V="
    if /I "!%%V!"=="https://127.0.0.1:9" set "%%V="
    if /I "!%%V!"=="http://localhost:9" set "%%V="
    if /I "!%%V!"=="https://localhost:9" set "%%V="
)

if not defined WEB_HOST set "WEB_HOST=127.0.0.1"
if not defined WEB_PORT set "WEB_PORT=8000"

echo 启动网页版中...
echo 本机访问: http://127.0.0.1:%WEB_PORT%
echo.

".venv\Scripts\python.exe" "web_app.py"

pause
