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
    echo        已装 winget 的电脑也可执行：winget install -e --id Python.Python.3.12
    pause
    exit /b 1
)

echo [1/4] 安装依赖（首次运行约 1 分钟）...
python -m pip install -q --upgrade pip
python -m pip install -q pyinstaller xlsxwriter pillow

echo [2/4] 正在打包桌面界面版（双击弹出操作窗口，约 1-2 分钟）...
if exist "build\备货标签打印工具" rd /s /q "build\备货标签打印工具"
python -m PyInstaller --noconfirm --onefile --windowed --clean --name 备货标签打印工具 label_gui.py

echo [3/4] 正在打包命令行工具（拖拽 html 或双击选文件，约 1-2 分钟）...
if exist "build\备货标签转Excel" rd /s /q "build\备货标签转Excel"
python -m PyInstaller --noconfirm --onefile --windowed --clean --name 备货标签转Excel export_labels_to_excel.py

if not exist "dist\备货标签打印工具.exe" (
    echo [错误] 打包失败，请把上方错误信息发给技术人员
    pause
    exit /b 1
)

echo [4/4] 打包完成！exe 已生成在 dist 文件夹中
echo        备货标签打印工具.exe  = 桌面界面版（推荐，支持每个标签打印多份）
echo        备货标签转Excel.exe   = 简单版（双击选文件/拖拽文件）
echo        用法：把 exe 和 preview.html 放在同一个文件夹里，双击 exe 即可
start "" "%~dp0dist"
pause
