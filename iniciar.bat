@echo off
cd /d "%~dp0"
echo ============================================================
echo  Gerador de Extrato para Faturamento - MEC
echo ============================================================
echo.

where python >nul 2>nul
if errorlevel 1 (
    echo [ERRO] Python nao foi encontrado no seu computador.
    echo Instale em https://www.python.org/downloads/ e marque a opcao
    echo "Add python.exe to PATH" durante a instalacao. Depois rode este
    echo arquivo de novo.
    pause
    exit /b 1
)

REM Usamos um ambiente virtual DENTRO desta pasta (.venv) em vez de instalar
REM no Python do sistema. Isso evita um bug comum do Python da Microsoft
REM Store, onde o caminho de instalacao dos pacotes fica tao longo que o
REM Windows recusa (erro de "Long Path").
if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" --version >nul 2>nul
    if errorlevel 1 (
        echo Ambiente local ".venv" existente esta quebrado. Recriando...
        rmdir /s /q ".venv"
    )
)

if not exist ".venv\Scripts\python.exe" (
    echo Criando ambiente local pela primeira vez, aguarde...
    python -m venv .venv
    if errorlevel 1 (
        echo [ERRO] Falha ao criar o ambiente local ".venv".
        pause
        exit /b 1
    )
)

echo Verificando dependencias (so demora na primeira vez)...
".venv\Scripts\python.exe" -m pip install --upgrade pip --quiet --disable-pip-version-check
".venv\Scripts\python.exe" -m pip install -r requirements.txt --quiet --disable-pip-version-check
if errorlevel 1 (
    echo [ERRO] Falha ao instalar as dependencias. Veja a mensagem acima.
    echo.
    echo Se o erro mencionar "Long Path" ou "OSError", uma alternativa e
    echo habilitar caminhos longos no Windows: pesquise por "Habilitar
    echo caminhos longos do Windows" ou acesse:
    echo https://pip.pypa.io/warnings/enable-long-paths
    pause
    exit /b 1
)

echo.
echo Abrindo o app no navegador...
echo (para fechar, feche esta janela ou aperte Ctrl+C)
echo.
".venv\Scripts\python.exe" -m streamlit run app.py

pause
