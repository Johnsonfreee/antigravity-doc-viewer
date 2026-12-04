@echo off
title Antigravity Doc Viewer 文档自动跳转补丁安装
echo ====================================================
echo       Doc Viewer 文档点击自动打开补丁启用程序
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

echo 正在检查 Antigravity 是否在后台运行...
tasklist /fi "imagename eq Antigravity.exe" | findstr /i "Antigravity.exe" >nul
if not errorlevel 1 goto RUNNING
goto NEXT_STEP

:RUNNING
echo [提示] 检测到 Antigravity 正在运行或在系统托盘常驻。
echo 正在自动安全退出所有残留的 Antigravity 进程...
taskkill /f /im Antigravity.exe >nul 2>&1
timeout /t 2 /nobreak >nul
echo [完成] 后台进程已完全清理。

:NEXT_STEP
echo.
echo 正在应用 Doc Viewer 独立文档路由补丁...
node "%~dp0apply-doc-viewer-router.mjs" %*

echo.
if errorlevel 1 goto ERROR
goto SUCCESS

:ERROR
echo [错误] 补丁启用失败，请检查上方报错信息。
goto END

:SUCCESS
echo ====================================================
echo [成功] Doc Viewer 文档自动跳转补丁已启用！
echo 提示：按住 Alt+左键 可临时使用原生视图，右侧栏支持切换「原生视图」。
echo 若同时安装了汉化补丁，二者可互不影响独立维护。
echo ====================================================

:END
echo.
pause