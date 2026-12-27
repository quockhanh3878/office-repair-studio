@echo off
setlocal
pushd "%~dp0Source" || exit /b 1
set "PY="
if exist "%LOCALAPPDATA%\Programs\Python\Launcher\py.exe" set "PY=%LOCALAPPDATA%\Programs\Python\Launcher\py.exe"
if defined PY goto probe
where py >nul 2>&1 && set "PY=py"
if defined PY goto probe
goto missing
:probe
"%PY%" -3.14 -B -c "import tkinter" >nul 2>&1
if not errorlevel 1 goto launch314
"%PY%" -3.15 -B -c "import tkinter" >nul 2>&1
if not errorlevel 1 goto launch315
goto missing
:launch314
"%PY%" -3.14 -B office_gui.py
goto result
:launch315
"%PY%" -3.15 -B office_gui.py
:result
set "RESULT=%ERRORLEVEL%"
if not "%RESULT%"=="0" pause
popd
exit /b %RESULT%
:missing
echo Python 3.14/3.15 voi Tkinter chua san sang. Khong tu cai them.
pause
popd
exit /b 1
