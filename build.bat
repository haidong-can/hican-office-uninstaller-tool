@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "PYTHONPATH=%~dp0.buildtools"
if not exist "%~dp0.buildtools\PyInstaller" (
    echo [1/3] 正在安装 PyInstaller 到本目录...
    python -m pip install pyinstaller --target "%~dp0.buildtools" --disable-pip-version-check -q
    if errorlevel 1 goto fail
)

echo [2/3] 正在打包 HICAN-OfficeUninstaller.exe ...
python -m PyInstaller --noconfirm --clean --onefile --noconsole --uac-admin ^
  --name HICAN-OfficeUninstaller ^
  --distpath "%~dp0" ^
  --workpath "%~dp0.build" ^
  --specpath "%~dp0.spec" ^
  office_uninstaller.py
if errorlevel 1 goto fail

echo [3/3] 清理临时文件...
if exist "%~dp0.build" rmdir /s /q "%~dp0.build"
if exist "%~dp0.spec" rmdir /s /q "%~dp0.spec"
echo.
echo 构建完成：%~dp0HICAN-OfficeUninstaller.exe
echo 请右键该文件，选择"以管理员身份运行"。
pause
exit /b 0

:fail
echo.
echo 构建失败。请确认已安装 Python 3.9+ 且可访问 PyPI。
pause
exit /b 1
