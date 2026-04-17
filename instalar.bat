@echo off
echo Instalando Alerta de Ponto...

set INSTALL_DIR=%LOCALAPPDATA%\AlertaDePonto

mkdir "%INSTALL_DIR%"
copy /Y "ponto_alerta.exe" "%INSTALL_DIR%"
copy /Y "logo.png" "%INSTALL_DIR%"

echo Criando inicializacao automatica...

set STARTUP=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup

echo start "" "%INSTALL_DIR%\ponto_alerta.exe" > "%STARTUP%\AlertaDePonto.bat"

echo Instalacao concluida!
echo O app iniciara automaticamente com o Windows.

pause