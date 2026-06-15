@echo off
chcp 65001 > nul
echo.
echo ============================================================
echo   CONFERIR PROTOCOLO - CICLO TARDE (14h)
echo ============================================================
echo.
echo IMPORTANTE: Use o export ATUALIZADO do Legal One (exportar agora).
echo O ciclo da tarde envia recobranca apenas para os fatais de hoje
echo que nao responderam ao e-mail da manha.
echo.

set BASE_FILE=
for /f "delims=" %%f in ('dir /b /o-d "base_agenda_*.xlsx" 2^>nul') do (
    if not defined BASE_FILE set BASE_FILE=%%f
)

set CP_FILE=
for /f "delims=" %%f in ('dir /b /o-d "cp_*.xlsx" 2^>nul') do (
    if not defined CP_FILE set CP_FILE=%%f
)

if not defined BASE_FILE (
    echo ERRO: Nenhum arquivo base_agenda_*.xlsx encontrado.
    pause
    exit /b 1
)

if not defined CP_FILE (
    echo ERRO: Nenhum arquivo cp_*.xlsx encontrado.
    pause
    exit /b 1
)

echo Base detectada : %BASE_FILE%
echo CPs detectados : %CP_FILE%
echo.

echo [1/2] Gerando relatorio da tarde...
python process_cp.py "%BASE_FILE%" "%CP_FILE%" --ciclo=tarde --dry-run
echo.

for /f "delims=" %%f in ('dir /b /o-d "relatorio_tarde_*.html" 2^>nul') do (
    start "" "%%f"
    goto :abre_ok2
)
:abre_ok2

echo Revise o relatorio. Os casos marcados como [JA COBRADO] sao os que
echo receberam e-mail esta manha. Antes de confirmar o disparo, sinalize
echo quais ja responderam para nao enviar recobranca desnecessaria.
echo.
pause

echo [2/2] Disparando recobranças...
python process_cp.py "%BASE_FILE%" "%CP_FILE%" --ciclo=tarde
echo.
pause
