@echo off
title ANLA - Gestor de Obligaciones
color 0A
echo.
echo  ╔══════════════════════════════════════════════╗
echo  ║                                              ║
echo  ║     ANLA - Gestor de Obligaciones            ║
echo  ║     Autoridad Nacional de Licencias           ║
echo  ║     Ambientales                               ║
echo  ║                                              ║
echo  ╚══════════════════════════════════════════════╝
echo.
echo  Iniciando aplicacion...
echo  (Se abrira en tu navegador automaticamente)
echo.

cd /d "%~dp0"
python -m streamlit run app.py

pause
