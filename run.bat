@echo off
cd /d "%~dp0"

rem -- Buscar entorno virtual con estructura Windows (Scripts\activate.bat)
if exist venv\Scripts\activate.bat (
    call venv\Scripts\activate.bat
    goto :run
)
if exist env\Scripts\activate.bat (
    call env\Scripts\activate.bat
    goto :run
)

rem -- Si no hay venv Windows, verificar que Python del sistema tenga las dependencias
python -c "import pandas, dotenv, openpyxl" 2>nul
if %errorlevel% neq 0 (
    echo.
    echo  No se encontro un entorno virtual de Windows valido.
    echo  Para crearlo, ejecuta estos comandos en esta carpeta:
    echo.
    echo    python -m venv venv
    echo    venv\Scripts\pip install -r requirements.txt
    echo.
    pause
    exit /b 1
)

:run
python gui.py
