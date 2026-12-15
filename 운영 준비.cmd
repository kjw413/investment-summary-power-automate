@echo off
setlocal
pushd "%~dp0"
if errorlevel 1 exit /b 1
py -B -X utf8 -c "import tkinter, openpyxl, pythoncom, win32crypt; import sys, pathlib; assert pathlib.Path(sys.executable).with_name('pythonw.exe').is_file(), 'pythonw.exe is missing'"
if errorlevel 1 goto missing
py -B -X utf8 build_flow.py
if errorlevel 1 goto failed
echo Ready. Open the start page in this folder.
popd
pause
exit /b 0
:missing
echo Check Python and Tcl/Tk, then install the packages with:
echo py -m pip install -r requirements.txt
goto failed
:failed
popd
pause
exit /b 1
