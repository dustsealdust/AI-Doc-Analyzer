@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================
echo  推送代码到 GitHub
echo ============================================
echo.
git status --short
echo.
git add -A
git commit -m "update"
echo.
echo ---- 正在推送，若弹出登录窗口请授权 ----
git push origin main
echo.
echo ============================================
echo  结束。上面若显示 "main -> main" 就是成功了。
echo ============================================
pause