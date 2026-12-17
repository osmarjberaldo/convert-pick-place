@echo off
setlocal
cd /d "%~dp0"
title PCB Converter - Build Script
echo ============================================
echo  PCB Pick and Place Converter - Build
echo ============================================
echo.

REM Instalar dependencias (caso nao tenha)
echo [1/3] Verificando dependencias...
python -m pip install --upgrade openpyxl pyinstaller --quiet
if errorlevel 1 (
    echo [ERRO] Falha ao instalar dependencias com pip.
    pause
    exit /b 1
)

echo.
echo [2/3] Gerando executavel...
python -m PyInstaller --onefile --windowed --name "PCB Converter" --add-data "README.md;." converter_app.py
if errorlevel 1 (
    echo.
    echo [ERRO] Falha na geracao do executavel com PyInstaller.
    pause
    exit /b 1
)

echo.
echo [3/3] Limpando arquivos temporarios...
if exist "PCB Converter.spec" del /f /q "PCB Converter.spec"
if exist "build" rmdir /s /q build

echo.
echo ============================================
echo  Executavel gerado com sucesso!
echo  Local: %~dp0dist\PCB Converter.exe
echo ============================================
pause

