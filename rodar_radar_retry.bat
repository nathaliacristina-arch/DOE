@echo off
rem ============================================================
rem  rodar_radar_retry.bat
rem  Execucao das 09:00 — re-processa o DOE somente se nenhum
rem  ato de cliente foi encontrado na execucao das 08:00.
rem ============================================================
cd /d C:\radar_regulatorio

set DB_PATH=C:\radar_regulatorio\radar_regulatorio.db
set EXCEL_PATH=C:\radar_regulatorio\radar_regulatorio_agua.xlsx
set CLIENTES_JSON=C:\radar_regulatorio\clientes.json
set REQUEST_TIMEOUT=15
set PYTHONUTF8=1
set PLAYWRIGHT_BROWSERS_PATH=C:\Users\nathalia.vidal\AppData\Local\ms-playwright
set DIGEST_SUBJECT=[Radar Regulatorio] Novidades do dia
set TEAMS_WEBHOOK_URL="https://generalwater.webhook.office.com/webhookb2/a87a9d5f-66a9-47e7-89ec-a9d0be0f1c38@6eee5430-d209-426b-a41f-d04d42ea63ed/IncomingWebhook/18b267a83b6d47759fdfa6daee97957a/5b517ad3-644a-453e-b092-811512aee348/V2ucm7-zt0E6H0evOo-HoJTgfCcfoPmphD2-okYth8hgI1"

if not exist C:\radar_regulatorio\logs mkdir C:\radar_regulatorio\logs

"C:\Users\nathalia.vidal\AppData\Local\Programs\Python\Python311\python.exe" -X utf8 C:\radar_regulatorio\bot.py --retry-doe >> C:\radar_regulatorio\logs\radar_%date:~6,4%-%date:~3,2%-%date:~0,2%.log 2>&1
