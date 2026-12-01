@echo off
cd /d "%~dp0"
echo ============================================
echo  Push to GitHub
echo ============================================
echo.
git status --short
echo.
git add -A
git commit -m "update"
echo.
echo ---- pushing, authorize if a window appears ----
git push origin main
echo.
echo ============================================
echo  Done. "main -^> main" above means success.
echo ============================================
pause