@echo off
setlocal
cd /d "%~dp0" || exit /b 1
chcp 65001 >nul
title TaxCompiler - 127.0.0.1:8510
if not exist "runtime\python.exe" (
  echo 请下载并完整解压 TaxCompiler-Windows-x64.zip。源码版请参照 README 安装。
  pause
  exit /b 1
)
echo 正在启动申报工作台，请保留本窗口。按 Ctrl+C 停止服务。
echo 浏览器未自动打开时，请访问 http://127.0.0.1:8510/
"runtime\python.exe" -B -X utf8 -m streamlit run app.py --server.address 127.0.0.1 --server.port 8510 --server.headless false --server.showEmailPrompt false --browser.serverAddress 127.0.0.1 --browser.gatherUsageStats false --server.fileWatcherType none
if errorlevel 1 (
  echo 启动失败。请检查是否已运行工作台、端口 8510 是否被占用及目录是否可写。
  pause
  exit /b 1
)
