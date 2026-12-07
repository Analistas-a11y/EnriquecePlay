@echo off
setlocal EnableExtensions EnableDelayedExpansion
chcp 65001 >nul
cd /d "%~dp0"
title Reiniciar - Enriquecimento Nova Vida

rem ============================================================
rem  REINICIAR.BAT
rem  1) encerra TODAS as copias do servidor que estao na porta
rem  2) limpa o cache (nao apaga uploads, exports, conversions, data nem .env)
rem  3) sobe uma unica copia limpa e confere se respondeu
rem  Use sempre que o programa nao subir, ficar travado ou mostrar tela antiga.
rem ============================================================

if not exist ".venv\Scripts\python.exe" (
    echo [ERRO] Ambiente Python nao encontrado em .venv\Scripts\python.exe
    pause
    exit /b 1
)

rem porta: PORT do .env (padrao 9376)
set "PORT=9376"
if exist ".env" (
    for /f "usebackq tokens=1,* delims==" %%a in (`findstr /b /i /c:"PORT=" ".env"`) do set "PORT=%%b"
)
set "PORT=%PORT: =%"

echo.
echo  Vai reiniciar o servidor na porta %PORT%.
echo  ATENCAO: um enriquecimento em andamento sera interrompido.
echo.
choice /c SN /t 5 /d S /m "Continuar (S) ou cancelar (N)? Segue sozinho em 5 segundos"
if errorlevel 2 (
    echo Cancelado.
    exit /b 0
)

echo.
echo [1/4] Encerrando copias antigas do servidor...
rem tudo que esta escutando na porta (o Windows deixa subir 2 copias na mesma porta; por isso pode haver mais de uma)
for /f "tokens=5" %%p in ('netstat -ano ^| findstr /r /c:":%PORT% .*LISTENING"') do (
    echo       encerrando PID %%p
    taskkill /f /t /pid %%p >nul 2>&1
)
rem copias desta pasta que ainda estejam vivas (ex.: presas, sem escutar)
powershell -NoProfile -Command "Get-CimInstance Win32_Process | Where-Object { $_.Name -eq 'python.exe' -and $_.CommandLine -like '*%CD%*app.py*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }" >nul 2>&1
ping -n 4 127.0.0.1 >nul

netstat -ano | findstr /r /c:":%PORT% .*LISTENING" >nul
if not errorlevel 1 (
    echo.
    echo [ERRO] A porta %PORT% continua ocupada. Feche manualmente a janela preta antiga do servidor
    echo        ou rode este arquivo como Administrador e tente de novo.
    echo        Processos na porta:
    netstat -ano | findstr /r /c:":%PORT% .*LISTENING"
    pause
    exit /b 1
)

echo [2/4] Limpando cache...
if exist "__pycache__" rmdir /s /q "__pycache__"
if exist "chunk_uploads" forfiles /p "chunk_uploads" /s /d -1 /c "cmd /c if @isdir==FALSE del /q @path" >nul 2>&1
ipconfig /flushdns >nul 2>&1
echo       __pycache__, pedacos de upload com mais de 1 dia e cache de DNS limpos.

echo [3/4] Iniciando o servidor em uma janela nova...
start "Enriquecimento Nova Vida - porta %PORT% (nao feche)" /d "%~dp0" cmd /k ".venv\Scripts\python.exe app.py"

echo [4/4] Aguardando o servidor responder...
set "OK=0"
for /l %%i in (1,1,30) do (
    if "!OK!"=="0" (
        ping -n 2 127.0.0.1 >nul
        for /f %%s in ('powershell -NoProfile -Command "try{(Invoke-WebRequest -UseBasicParsing -TimeoutSec 3 http://127.0.0.1:%PORT%/api/health).StatusCode}catch{0}"') do if "%%s"=="200" set "OK=1"
    )
)

echo.
if "%OK%"=="1" (
    echo [OK] Servidor no ar: http://localhost:%PORT%
    call :testa_tunel
) else (
    echo [ERRO] O servidor nao respondeu em 30 segundos.
    echo        Veja a janela preta "Enriquecimento Nova Vida" que abriu: a mensagem de erro aparece nela.
)
echo.
pause
endlocal
exit /b 0

:testa_tunel
rem confere o endereco publico (tunel do VS Code). Se o .env nao tiver BACKEND_URL, so avisa.
set "TUNEL=https://f478974f-9376.brs.devtunnels.ms"
for /f %%s in ('powershell -NoProfile -Command "try{(Invoke-WebRequest -UseBasicParsing -TimeoutSec 15 %TUNEL%/api/health).StatusCode}catch{0}"') do set "TS=%%s"
if "%TS%"=="200" (
    echo [OK] Tunel respondendo: %TUNEL%
) else (
    echo [AVISO] O servidor esta no ar, mas o TUNEL nao responde. No VS Code: aba Ports,
    echo         botao direito na porta %PORT% - Stop Forwarding Port - depois Forward a Port %PORT% e Port Visibility Public.
)
exit /b 0
