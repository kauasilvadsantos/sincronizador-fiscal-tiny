@echo off
title Sincronizador Tiny ERP - Z4 AUTO
color 17

echo.
echo  =====================================================
echo       SINCRONIZADOR DADOS FISCAIS - TINY ERP
echo                      Z4 AUTO
echo  =====================================================
echo.

python --version >nul 2>&1
IF %ERRORLEVEL% EQU 0 (
    set PYTHON_CMD=python
    goto instalar_libs
)

py --version >nul 2>&1
IF %ERRORLEVEL% EQU 0 (
    set PYTHON_CMD=py
    goto instalar_libs
)

echo  [!] Python nao encontrado. Baixando...
powershell -Command "Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.11.9/python-3.11.9-amd64.exe' -OutFile '%TEMP%\python_installer.exe'"

IF NOT EXIST "%TEMP%\python_installer.exe" (
    echo  [ERRO] Nao foi possivel baixar o Python.
    echo  Acesse python.org/downloads e instale manualmente.
    pause
    exit /b 1
)

echo  Instalando Python...
"%TEMP%\python_installer.exe" /quiet InstallAllUsers=0 PrependPath=1 Include_pip=1
timeout /t 5 >nul

set PYTHON_CMD=python
echo  [OK] Python instalado!

:instalar_libs
echo.
echo  Verificando bibliotecas...

%PYTHON_CMD% -c "import requests" >nul 2>&1
IF %ERRORLEVEL% NEQ 0 (
    echo  Instalando requests...
    %PYTHON_CMD% -m pip install requests --quiet
)

%PYTHON_CMD% -c "import openpyxl" >nul 2>&1
IF %ERRORLEVEL% NEQ 0 (
    echo  Instalando openpyxl...
    %PYTHON_CMD% -m pip install openpyxl --quiet
)

echo  [OK] Bibliotecas prontas!
echo.

SET SCRIPT_PATH=%~dp0sincronizar_tiny.py

IF NOT EXIST "%SCRIPT_PATH%" (
    echo  [ERRO] Arquivo sincronizar_tiny.py nao encontrado!
    echo  Coloque os 3 arquivos na mesma pasta.
    pause
    exit /b 1
)

echo  Abrindo o programa...
%PYTHON_CMD% "%SCRIPT_PATH%"

IF %ERRORLEVEL% NEQ 0 (
    echo.
    echo  [ERRO] O programa encerrou com erro.
    pause
)