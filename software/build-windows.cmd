@echo off
setlocal
pushd "%~dp0.." || exit /b 1

py -3.11-64 -m venv .venv-windows || goto :failure
".venv-windows\Scripts\python.exe" -m pip install -r software\requirements-windows.txt || goto :failure
".venv-windows\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed --name "ITC Reconciliation" --icon icon.ico --add-data "icon.ico:." --add-data "website/static/images/logo.jpg:website/static/images" --hidden-import openpyxl --hidden-import xlsxwriter --hidden-import jinja2 software\desktop.py || goto :failure

popd
exit /b 0

:failure
popd
exit /b 1
