@echo off
REM Recarga COMPLETA (toda la campana) SOLO de Descarte de bayas y racimos.
cd /d "%~dp0"
if exist "%USERPROFILE%\anaconda3\Scripts\activate.bat" call "%USERPROFILE%\anaconda3\Scripts\activate.bat" "%USERPROFILE%\anaconda3"
set PY=python
python --version >nul 2>&1 || set PY=py
set PEDREGAL_SOLO_TABLAS=Descarte
echo Recargando SOLO DESCARTE (bayas y racimos) desde el inicio de la campana...
%PY% 4_extraer_tablas.py --completo
set PEDREGAL_SOLO_TABLAS=
echo.
echo Listo. Revisa resumen_tablas.txt. Si la plataforma esta abierta, presiona R.
pause
