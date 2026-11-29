@echo off
REM Projeto Aplicado I - Schulz S.A. - gera o Schulz_Calibracao.exe (AV04)
REM Requisito: Python 3.10+ instalado e no PATH.
cd /d "%~dp0"
python -m pip install --upgrade pyinstaller
python build_exe.py
pause
