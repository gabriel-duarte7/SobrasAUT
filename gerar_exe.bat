@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo [1/2] Empacotando o MonitorSobras em um unico executavel...
pyinstaller ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --noconsole ^
  --name "MonitorSobras" ^
  --specpath "%~dp0build" ^
  --distpath "%~dp0App_Final" ^
  --workpath "%~dp0build" ^
  --hidden-import servidor_sobras ^
  --add-data "%~dp0index.html;." ^
  --add-data "%~dp0styles.css;." ^
  "%~dp0app_desktop.py"

if errorlevel 1 (
  echo.
  echo Falha ao gerar o executavel. Confira a mensagem acima.
  pause
  exit /b 1
)

echo [2/2] Limpando sobras de compilacao...
rmdir /s /q "%~dp0build" 2>nul

echo.
echo Pronto! Executavel salvo em: App_Final\MonitorSobras.exe
pause