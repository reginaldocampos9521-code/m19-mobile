@echo off
chcp 65001 >nul
echo Instalando a tarefa "M19 - Copia vistorias para a rede" (a cada 15 minutos)...
schtasks /create /f /sc minute /mo 15 /tn "M19 - Copia vistorias para a rede" /tr "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"%~dp0m19_copia_rede.ps1\""
echo.
echo Fazendo a primeira copia agora...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0m19_copia_rede.ps1"
echo.
echo Ultimas linhas do registro:
powershell.exe -NoProfile -Command "Get-Content -Tail 8 '%~dp0m19_copia_rede.log'"
echo.
pause
