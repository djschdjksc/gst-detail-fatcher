@echo off
echo ========================================
echo    GST Auto-Pilot - Library Installer
echo ========================================
echo.
echo [1/2] Installing required libraries...
echo.

pip install --upgrade pip
pip install -r requirements.txt

echo.
echo [2/2] Installation Complete!
echo.
pause