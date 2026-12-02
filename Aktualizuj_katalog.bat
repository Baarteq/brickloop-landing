@echo off
setlocal
REM Plik Excel pozostaje poza publicznym repozytorium.
REM Domyslnie: plik Excel znajduje sie folder wyzej niz repozytorium strony.
set "REPO_DIR=%~dp0"
set "WORKBOOK=%REPO_DIR%..\BrixSub_MVP_operacyjny.xlsx"

py -m pip show openpyxl >nul 2>&1
if errorlevel 1 (
  echo Instalowanie wymaganej biblioteki openpyxl...
  py -m pip install openpyxl
  if errorlevel 1 (
    echo Nie udalo sie zainstalowac openpyxl.
    pause
    exit /b 1
  )
)

py "%REPO_DIR%sync_catalog.py" --input "%WORKBOOK%" --output "%REPO_DIR%catalog.json"
if errorlevel 1 (
  echo.
  echo Synchronizacja nie powiodla sie. Sprawdz komunikat bledu.
  pause
  exit /b 1
)

echo.
echo Katalog zaktualizowany. Teraz zatwierdz i wypchnij zmiane catalog.json do GitHub.
pause
