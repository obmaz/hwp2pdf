@echo off
setlocal
pushd "%~dp0" || exit /b 1

echo [1/2] Installing required packages...
python -m pip install -r requirements.txt
if errorlevel 1 goto :failed

echo.
echo [2/2] Building EXE...
python -m PyInstaller --noconfirm HWP_to_PDF.spec
if errorlevel 1 goto :failed

echo.
echo Build complete! Check the 'dist' folder for 'HWP_to_PDF.exe'.
popd
exit /b 0

:failed
echo Build failed. See the error above. 1>&2
popd
exit /b 1
