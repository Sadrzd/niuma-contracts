@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo ============================================================
echo   牛马合同生成器 测试版 1.0  —— 打包脚本
echo ============================================================
echo.

where python >nul 2>nul
if errorlevel 1 (
    echo [x] 没找到 python，请先把 Python 3.12 加进 PATH
    pause
    exit /b 1
)

echo [1/4] 安装依赖 ...
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo [x] 依赖安装失败
    pause
    exit /b 1
)

echo [2/4] 打包主程序 ...
python -m PyInstaller --noconfirm --clean build.spec
if errorlevel 1 (
    echo [x] 主程序打包失败
    pause
    exit /b 1
)

echo [3/4] 准备安装包 payload ...
if not exist "build\payload" mkdir "build\payload"
copy /y "dist\牛马合同生成器.exe" "build\payload\牛马合同生成器.exe" >nul
if exist "build\使用说明.txt" copy /y "build\使用说明.txt" "build\payload\使用说明.txt" >nul
if exist "dist\卸载.exe" copy /y "dist\卸载.exe" "build\payload\卸载.exe" >nul

echo [4/4] 打包安装程序 ...
if not exist "build\installer_app.py" (
    echo [!] 跳过：找不到 build\installer_app.py
    goto done
)
python -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "牛马合同生成器-测试版1.0-安装程序" --icon "build\app.ico" ^
  --add-data "payload;payload" --exclude-module pandas --exclude-module numpy ^
  --distpath "build\dist" --workpath "build\tmp" --specpath "build\tmp" ^
  "build\installer_app.py"

:done
echo.
echo ============================================================
echo   完成：
echo     主程序   dist\牛马合同生成器.exe
echo     安装包   build\dist\牛马合同生成器-测试版1.0-安装程序.exe
echo ============================================================
pause
