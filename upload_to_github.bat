@echo off
chcp 65001 >nul
echo.
echo ========================================
echo GitHub Upload Script
echo ========================================
echo.
echo 这个脚本将帮助你上传代码到GitHub
echo.

REM 检查是否已经设置了remote
git remote -v | findstr "origin" >nul
if %errorlevel% equ 0 (
    echo ✓ Remote origin 已经配置
    echo.
    echo 现在可以直接推送：
    echo   git push -u origin master
    echo.
) else (
    echo ✗ Remote origin 未配置
    echo.
    echo 请按照以下步骤操作：
    echo.
    echo 1. 访问 https://github.com/new 创建新仓库
    echo    - Repository name: excel-pivot-table-analyzer
    echo    - 不要勾选 "Initialize with README"
    echo.
    echo 2. 创建后，运行以下命令（替换 YOUR_USERNAME）:
    echo    git remote add origin https://github.com/YOUR_USERNAME/excel-pivot-table-analyzer.git
    echo    git push -u origin master
    echo.
    echo 或者使用SSH:
    echo    git remote add origin git@github.com:YOUR_USERNAME/excel-pivot-table-analyzer.git
    echo    git push -u origin master
    echo.
)

echo ========================================
echo 当前Git状态
echo ========================================
git status
echo.

pause
