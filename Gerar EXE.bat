@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Fechando o OS Manager se estiver aberto...
taskkill /F /IM "OS Manager.exe" >nul 2>&1
timeout /t 2 >nul
echo Limpando geracoes anteriores...
if exist "dist"  rmdir /S /Q "dist"
if exist "build" rmdir /S /Q "build"
if exist "OS Manager.spec" del /Q "OS Manager.spec"
echo Instalando dependencias (pode demorar)...
python -m pip install --upgrade pyinstaller pandas openpyxl pywinauto pyautogui pyperclip keyring
if errorlevel 1 ( echo. & echo ERRO ao instalar dependencias. & pause & exit /b 1 )
echo.
echo Gerando o aplicativo (arquivo unico - pode demorar)...
python -m PyInstaller --noconfirm --clean --windowed --name "OS Manager" ^
  --hidden-import pandas --hidden-import openpyxl ^
  --hidden-import pywinauto --hidden-import pyautogui ^
  --hidden-import pyperclip --hidden-import keyring ^
  --hidden-import keyring.backends.Windows ^
  "OSManager.py"
if exist "read_terminal.ps1" copy /Y "read_terminal.ps1" "dist\OS Manager\" >nul
echo.
if exist "dist\OS Manager\OS Manager.exe" (
  echo PRONTO! Aplicativo em: dist\OS Manager\OS Manager.exe
) else (
  echo FALHOU. Leia as linhas acima e verifique o erro.
)
pause
