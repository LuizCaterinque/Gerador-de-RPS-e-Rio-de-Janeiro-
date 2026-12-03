@echo off
title Criar programa Gerador RPS-e
echo ============================================
echo   Criando o programa (.exe) - Gerador RPS-e
echo ============================================
echo.

rem --- a pasta pode estar na rede (\\servidor\...): o CMD nao aceita isso, entao usa pushd ---
pushd "%~dp0"
echo Pasta dos arquivos: %CD%

rem --- procura o arquivo do programa (aceita nomes como "gerador rpse (1).py") ---
set SCRIPT=
for %%F in (gerador*rpse*.py) do set SCRIPT=%%F
if "%SCRIPT%"=="" goto semarquivo
echo Programa encontrado: %SCRIPT%

rem --- copia para uma pasta local do computador (mais rapido e seguro que a rede) ---
set TRAB=%LOCALAPPDATA%\gerador_rpse_build
if not exist "%TRAB%" mkdir "%TRAB%"
copy /Y "%SCRIPT%" "%TRAB%\" >nul
if errorlevel 1 goto erro
copy /Y icone*.ico "%TRAB%\" >nul 2>nul
popd
cd /d "%TRAB%"

set ICONE=
for %%I in (icone*.ico) do set ICONE=--icon "%%I"

rem --- acha o Python de verdade (o atalho da Microsoft Store nao conta) ---
set PY=
py -3 --version >nul 2>nul && set PY=py -3
if "%PY%"=="" python --version >nul 2>nul && set PY=python
if "%PY%"=="" if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" set PY="%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
if "%PY%"=="" goto instalarpython
:temPython

echo.
echo Esta janela pode demorar 2 a 5 minutos. Nao feche!
echo.
echo [1/3] Instalando as ferramentas...
%PY% -m ensurepip --upgrade >nul 2>nul
%PY% -m pip install reportlab pyinstaller
if errorlevel 1 goto erro

echo.
echo [2/3] Criando o programa...
%PY% -m PyInstaller --onefile --windowed --noconfirm --clean --name "Gerador RPS-e" %ICONE% "%SCRIPT%"
if errorlevel 1 goto erro

echo.
echo [3/3] Copiando para a Area de Trabalho...
for /f "delims=" %%D in ('powershell -NoProfile -Command "[Environment]::GetFolderPath('Desktop')"') do set DESK=%%D
copy /Y "dist\Gerador RPS-e.exe" "%DESK%\" >nul

echo.
echo ============================================
echo   PRONTO! O programa esta na Area de Trabalho:
echo   Gerador RPS-e
echo ============================================
echo Para usar em outro computador, copie esse arquivo .exe.
echo.
pause
exit /b 0

:instalarpython
echo.
echo O Python nao esta instalado. Vou instalar sozinho.
echo (precisa de internet; demora 2 a 3 minutos)
set PYINST=%TEMP%\python-3.13.14-amd64.exe
if exist "%PYINST%" del "%PYINST%"
powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -UseBasicParsing -Uri 'https://www.python.org/ftp/python/3.13.14/python-3.13.14-amd64.exe' -OutFile '%PYINST%'"
if not exist "%PYINST%" goto sempython
start /wait "" "%PYINST%" /quiet InstallAllUsers=0 PrependPath=1 Include_launcher=0 Include_test=0 Include_doc=0 "TargetDir=%LOCALAPPDATA%\Programs\Python\Python313"
timeout /t 8 /nobreak >nul
if not exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" goto sempython
set PY="%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
echo Python instalado!
goto temPython

:sempython
echo.
echo ============================================
echo   NAO CONSEGUI INSTALAR O PYTHON sozinho.
echo.
echo   1. Instale o Python (arquivo python-...exe)
echo   2. Na 1a tela, marque Add python.exe to PATH
echo   3. Clique em Install Now e espere terminar
echo   4. Rode este criar_exe.bat de novo
echo ============================================
pause
exit /b 1

:semarquivo
echo.
echo ============================================
echo   NAO ACHEI o arquivo do programa nesta pasta:
echo   %CD%
echo.
echo   Coloque o arquivo gerador_rpse.py NA MESMA
echo   PASTA do criar_exe.bat e rode de novo.
echo.
echo   Arquivos .py que existem nesta pasta:
dir /b *.py
echo ============================================
pause
exit /b 1

:erro
echo.
echo ============================================
echo   DEU ERRO. Tire um print desta janela e
echo   mande para o Claude.
echo ============================================
pause
exit /b 1
