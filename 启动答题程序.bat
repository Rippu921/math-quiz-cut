@echo off
rem Launch the quiz app. You can also drag a .doc / .docx / .pdf paper onto this file.
set "APP=%~dp0quiz_app.py"
where pythonw >nul 2>nul
if %errorlevel%==0 (
    start "" pythonw "%APP%" %*
) else (
    start "" "C:\Users\28459\AppData\Local\Programs\Python\Python315\pythonw.exe" "%APP%" %*
)
