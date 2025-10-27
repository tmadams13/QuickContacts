@echo off
echo Installing required libraries...
echo.

:: Installed and upgrade pip
python -m ensurepip --upgrade
python -m pip install --upgrade pip setuptools wheel

:: Install required packages, upgrade if present
python -m pip install --upgrade pandas
python -m pip install --upgrade openpyxl
python -m pip install --upgrade ttkbootstrap

echo.
echo Installation complete
pause

