@echo off
:: Altera o codepage do console para UTF-8 para exibir os caracteres especiais corretamente
chcp 65001 > nul

cd /d "%~dp0"
echo ==================================================
echo  INICIANDO AUTOMAÇÃO DE NO SHOW
echo ==================================================
python app.py
echo ==================================================
echo.
pause
