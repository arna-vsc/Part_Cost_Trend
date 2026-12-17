@echo off
cd /d "C:\Users\HP-PC\Desktop\project_mgp"
git add -A
git diff --cached --quiet
if %errorlevel% equ 0 (
    echo Koi naya change nahi mila, push karne ki zaroorat nahi hai.
) else (
    git commit -m "Update MGP project files"
    git push origin main
)
pause