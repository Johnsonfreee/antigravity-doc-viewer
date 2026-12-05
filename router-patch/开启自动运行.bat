@echo off
title Doc Viewer 开启每次启动自动运行
echo ====================================================
echo          Doc Viewer 开启每次启动自动运行
echo ====================================================
echo.
where node >nul 2>&1
if errorlevel 1 (
  echo [错误] 未检测到 Node.js 运行环境。
  echo 请先前往 https://nodejs.org/ 下载安装 Node.js ^(建议 LTS 版本^) 后重试。
  echo.
  pause
  exit /b 1
)

node "%~dp0setup-autostart.mjs" enable %*
echo.
if errorlevel 1 (
  echo [错误] 配置 Doc Viewer 自动运行失败，请检查上方报错信息。
) else (
  echo ====================================================
  echo [成功] 已配置开机自动检查 + 启动 Antigravity 时自动校验 Doc Viewer！
  echo ====================================================
)
echo.
pause