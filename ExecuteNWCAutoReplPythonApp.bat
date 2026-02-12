@echo on
"C:\Python\Python310\Python.exe" "C:\nwc\NWCAutoRepl\NWCAutoRepl.py"

if  errorlevel 1 goto ERROR
echo SUCCESSFUL
exit /b 0

:ERROR
echo Failed
cmd /k
exit /b 1
