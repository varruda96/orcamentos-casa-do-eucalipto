@echo off
chcp 65001 >nul
title Instalador - Casa do Eucalipto v3 (Nuvem + Desktop)
color 2F
cd /d "%~dp0"

echo ============================================================
echo   INSTALADOR - CASA DO EUCALIPTO ORCAMENTOS v3 (FIRESTORE)
echo ============================================================
echo.

python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [1/3] Python nao encontrado. Instalando Python 3.12 via Winget...
    winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
    echo.
    echo Python instalado! Feche esta janela e de duplo clique em 1_INSTALAR_TUDO.bat novamente.
    pause
    exit /b
) else (
    echo [1/3] Python detectado com sucesso.
)

echo [2/3] Instalando dependencias do sistema...
python -m pip install --upgrade pip
pip install -r requirements.txt

echo [3/3] Criando atalho estilo aplicativo na Area de Trabalho...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; $desk = [System.Environment]::GetFolderPath('Desktop'); $sc = $ws.CreateShortcut((Join-Path $desk 'Casa do Eucalipto - Orcamentos.lnk')); $sc.TargetPath = 'wscript.exe'; $sc.Arguments = '\"' + (Join-Path '%~dp0' 'iniciar_app.vbs') + '\"'; $sc.WorkingDirectory = '%~dp0'.TrimEnd('\'); $ico = Join-Path '%~dp0' 'logo.ico'; if (Test-Path $ico) { $sc.IconLocation = $ico }; $sc.Description = 'Sistema de Orcamentos - Casa do Eucalipto'; $sc.Save()"

echo.
echo ============================================================
echo   TUDO PRONTO!
echo ============================================================
pause
