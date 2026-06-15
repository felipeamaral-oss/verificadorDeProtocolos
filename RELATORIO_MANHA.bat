@echo off
chcp 65001 > nul
echo.
echo ============================================================
echo   CONFERIR PROTOCOLO - FASE 1: RELATORIO DA MANHA (8h)
echo ============================================================
echo.
echo EXPORTS NECESSARIOS DO LEGAL ONE (antes de continuar):
echo   - base_agenda_DDMM.xlsx  ^(base completa de tarefas^)
echo   - cp_DDMM.xlsx           ^(relatorio Conferir Protocolo^)
echo.
echo Salve os arquivos nesta pasta com esse padrao de nome.
echo.
pause

REM Detecta o arquivo de base (mais recente na pasta)
set BASE_FILE=
for /f "delims=" %%f in ('dir /b /o-d "base_agenda_*.xlsx" 2^>nul') do (
    if not defined BASE_FILE set BASE_FILE=%%f
)

REM Detecta o arquivo de CPs (mais recente na pasta)
set CP_FILE=
for /f "delims=" %%f in ('dir /b /o-d "cp_*.xlsx" 2^>nul') do (
    if not defined CP_FILE set CP_FILE=%%f
)

if not defined BASE_FILE (
    echo ERRO: Nenhum arquivo base_agenda_*.xlsx encontrado nesta pasta.
    echo Exporte e renomeie antes de continuar.
    pause
    exit /b 1
)

if not defined CP_FILE (
    echo ERRO: Nenhum arquivo cp_*.xlsx encontrado nesta pasta.
    echo Exporte e renomeie antes de continuar.
    pause
    exit /b 1
)

echo Base detectada : %BASE_FILE%
echo CPs detectados : %CP_FILE%
echo.

echo Gerando relatorio...
python process_cp.py "%BASE_FILE%" "%CP_FILE%" --ciclo=manha --dry-run
echo.

REM Abre o relatório no navegador
for /f "delims=" %%f in ('dir /b /o-d "relatorio_manha_*.html" 2^>nul') do (
    start "" "%%f"
    goto :abre_ok
)
:abre_ok

echo ============================================================
echo   PROXIMOS PASSOS (fazer no Legal One antes da Fase 2):
echo.
echo   A - Prazo cumprido: confirmar nos autos e cumprir o CP
echo   B - Cancelado: cancelar o CP no Legal One
echo   C - Sem fatal: calcular e preencher o Prazo Fatal
echo.
echo   Quando terminar, execute DISPARAR_MANHA.bat
echo   (reexporte a base antes de disparar)
echo ============================================================
echo.
pause
