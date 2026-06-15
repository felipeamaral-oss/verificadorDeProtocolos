@echo off
chcp 65001 > nul
echo.
echo ============================================================
echo   CONFERIR PROTOCOLO - FASE 2: DISPARO DA MANHA (9h)
echo ============================================================
echo.
echo ATENCAO: antes de continuar, reexporte a base do Legal One.
echo Isso garante que os prazos fatais preenchidos na Fase 1
echo (categoria C) sejam capturados e recebam e-mail se necessario.
echo.
echo Reexporte:
echo   - base_agenda_DDMM.xlsx  (base completa atualizada)
echo   - cp_DDMM.xlsx           (relatorio CP atualizado)
echo.
echo Salve na mesma pasta, com o mesmo nome, substituindo os anteriores.
echo.
pause

REM Detecta o arquivo de base mais recente (deve ser o recém-exportado)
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

echo [1/2] Gerando relatorio atualizado...
python process_cp.py "%BASE_FILE%" "%CP_FILE%" --ciclo=manha --dry-run
echo.

REM Abre relatório atualizado no navegador
for /f "delims=" %%f in ('dir /b /o-d "relatorio_manha_*.html" 2^>nul') do (
    start "" "%%f"
    goto :abre_ok
)
:abre_ok

echo Revise o relatorio atualizado.
echo Casos que eram C e agora tem fatal preenchido aparecem como D ou E.
echo.
pause

echo [2/2] Disparando e-mails (categorias D e E)...
python process_cp.py "%BASE_FILE%" "%CP_FILE%" --ciclo=manha
echo.
pause
