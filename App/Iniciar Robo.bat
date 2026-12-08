@echo off
rem Abre o Robo de saida e chegada (precisa do Chrome logado no JMS com a extensao do robo)
cd /d "%~dp0"
if exist "%~dp0..\Robo de saida e chegada.exe" (
  start "" "%~dp0..\Robo de saida e chegada.exe"
  exit /b
)
rem Sem o .exe: roda pelo Python e mostra o erro se falhar
python -c "import openpyxl" 2>nul || (
  echo Python ou openpyxl nao encontrado. Instale o Python ^(python.org^) e rode: python -m pip install openpyxl
  pause
  exit /b
)
python "%~dp0robo.py" || pause
