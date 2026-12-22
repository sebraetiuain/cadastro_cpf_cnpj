@echo off
setlocal
title Consulta CPF-CNPJ - preparando
cd /d "%~dp0"
echo.
echo   Preparando o programa neste computador.
echo   Acontece so na primeira vez e leva cerca de 1 minuto. Nao feche esta janela.
echo.
if not exist "pacote_python\python-win64.zip.001" goto sem_pacote
set "ZIP=%TEMP%\consulta_cpf_cnpj_python.zip"
if exist "%ZIP%" del /f /q "%ZIP%"
if exist "runtime_antigo" rmdir /s /q "runtime_antigo"
if exist "runtime" ren "runtime" "runtime_antigo"
if exist "runtime" goto em_uso
if exist "runtime_antigo" rmdir /s /q "runtime_antigo"
echo   [1/3] Juntando o pacote do Python...
set "LISTA="
for %%f in ("pacote_python\python-win64.zip.0*") do call set "LISTA=%%LISTA%%+"%%~f""
copy /b %LISTA:~1% "%ZIP%" >nul
if errorlevel 1 goto erro
echo   [2/3] Extraindo...
mkdir "runtime"
tar -xf "%ZIP%" -C "runtime" 2>nul
if not exist "runtime\pythonw.exe" powershell -NoProfile -Command "Expand-Archive -LiteralPath $env:ZIP -DestinationPath 'runtime' -Force"
del /f /q "%ZIP%" >nul 2>nul
if not exist "runtime\pythonw.exe" goto erro
echo   [3/3] Conferindo...
"runtime\python.exe" -c "import tkinter, customtkinter, openpyxl, playwright"
if errorlevel 1 goto erro
copy /y "pacote_python\versao.txt" "runtime\versao.txt" >nul
"runtime\python.exe" -c "import hashlib;open('runtime/requisitos.sha','w').write(hashlib.sha256(open('requirements.txt','rb').read()).hexdigest())"
echo.
echo   Tudo pronto.
exit /b 0

:sem_pacote
echo   A pasta pacote_python esta faltando. Baixe o programa completo de novo.
goto fim
:em_uso
echo   O programa parece estar aberto. Feche-o e abra de novo.
goto fim
:erro
echo.
echo   Nao consegui preparar o programa. Verifique se ha espaco no disco e
echo   se o antivirus nao bloqueou a pasta. Mande uma foto desta janela ao suporte.
:fim
echo.
pause
exit /b 1
