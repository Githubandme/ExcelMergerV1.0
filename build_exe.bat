@echo off
echo Activating Python 3.13.7 virtual environment...
call excel_env_313\Scripts\activate.bat
echo Building Excel Merger Application into executable...
pyinstaller excel_merger.spec
echo Build completed. Find the executable in the 'dist' folder.
pause