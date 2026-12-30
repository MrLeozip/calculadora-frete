@echo off
chcp 65001 >nul
title Gerando a Calculadora de Frete
cd /d "%~dp0"
echo.
echo  Gerando o CalculadoraFrete.exe (leva alguns minutos)...
echo.
set "PY=python"
where py >nul 2>nul
if %errorlevel%==0 set "PY=py -3"
%PY% --version
if errorlevel 1 (
  echo.
  echo  ERRO: Python nao encontrado.
  echo  Instale pelo site python.org e, na primeira tela do instalador,
  echo  marque "Add python.exe to PATH". Depois rode este arquivo de novo.
  pause
  exit /b 1
)
%PY% -m pip install --upgrade pip
%PY% -m pip install --upgrade openpyxl pyinstaller
if errorlevel 1 (
  echo.
  echo  ERRO ao baixar os componentes. Verifique a internet e rode de novo.
  pause
  exit /b 1
)
%PY% -m PyInstaller --noconfirm --clean --onefile --windowed --name CalculadoraFrete --icon dados\icone.ico --add-data "dados;dados" calc_frete.py
if exist "dist\CalculadoraFrete.exe" (
  copy /y "dist\CalculadoraFrete.exe" "%~dp0CalculadoraFrete.exe" >nul
  rmdir /s /q build >nul 2>nul
  rmdir /s /q dist >nul 2>nul
  del /q CalculadoraFrete.spec >nul 2>nul
  echo.
  echo  PRONTO! O arquivo CalculadoraFrete.exe esta nesta pasta.
) else (
  echo.
  echo  ERRO: o .exe nao foi gerado. Tire um print desta janela e mande.
)
echo.
pause
