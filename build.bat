@echo off
chcp 65001 >nul
REM ============================================================
REM  一键打包脚本：在 Windows 电脑上双击运行，
REM  自动安装环境并用 PyInstaller 生成 exe
REM  （需要联网；需先安装 Python，见下方提示）
REM ============================================================
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo [错误] 未检测到 Python。
    echo        请先到 https://www.python.org/downloads/ 下载安装 Python 3.x
    echo        安装第一步务必勾选 "Add python.exe to PATH"
    pause
    exit /b 1
)

echo [1/3] 安装依赖（首次运行约 1 分钟）...
python -m pip install -q --upgrade pip
python -m pip install -q pyinstaller xlsxwriter pillow

echo [2/3] 正在打包（约 1-2 分钟，请稍候）...
python -m PyInstaller --onefile --windowed --clean --name 备货标签转Excel export_labels_to_excel.py

if not exist "dist\备货标签转Excel.exe" (
    echo [错误] 打包失败，请把上方错误信息发给技术人员
    pause
    exit /b 1
)

echo [3/3] 打包完成！exe 已生成在 dist 文件夹中
start "" "%~dp0dist"
pause
