# ==============================================================================
# configurar_agendamento.ps1
# Registra as 3 tarefas do Radar Regulatorio no Agendador de Tarefas do Windows.
#
# Tarefas registradas:
#   "Radar DOE"                 - 08:00 - busca DOE-SP
#   "Radar DOE - Retry"         - 09:00 - re-processa DOE se nao encontrou nada
#   "Radar Fontes Regulatorias" - 08:00 - busca fontes regulatorias
#
# Uso padrao:
#   .\configurar_agendamento.ps1
#
# Horarios personalizados:
#   .\configurar_agendamento.ps1 -HorarioDOE 07:30 -HorarioRetry 08:30 -HorarioFontes 08:00
#
# Para remover as tarefas:
#   Unregister-ScheduledTask -TaskName "Radar DOE" -Confirm:$false
#   Unregister-ScheduledTask -TaskName "Radar DOE - Retry" -Confirm:$false
#   Unregister-ScheduledTask -TaskName "Radar Fontes Regulatorias" -Confirm:$false
# ==============================================================================

param(
    [string]$HorarioDOE    = "08:00",
    [string]$HorarioRetry  = "09:00",
    [string]$HorarioFontes = "08:00"
)

$ErrorActionPreference = "Stop"

$Dir = "C:\radar_regulatorio"

# Verifica se os arquivos necessarios existem
foreach ($arq in @("$Dir\rodar_doe.bat", "$Dir\rodar_doe_retry.bat", "$Dir\rodar_fontes.bat", "$Dir\bot.py")) {
    if (-not (Test-Path $arq)) {
        Write-Host "ERRO: arquivo nao encontrado: $arq" -ForegroundColor Red
        exit 1
    }
}

# Garante que o diretorio de logs existe
$LogDir = "$Dir\logs"
if (-not (Test-Path $LogDir)) {
    New-Item -ItemType Directory -Force -Path $LogDir | Out-Null
}

# ------------------------------------------------------------------------------
# Funcao para registrar uma tarefa agendada
# ------------------------------------------------------------------------------
function Register-RadarTask {
    param(
        [string]$Nome,
        [string]$Bat,
        [string]$Horario,
        [string]$Descricao
    )

    $acao = New-ScheduledTaskAction `
        -Execute          "cmd.exe" `
        -Argument         ("/c `"" + $Bat + "`"") `
        -WorkingDirectory $Dir

    $gatilho = New-ScheduledTaskTrigger -Weekly -At $Horario `
        -DaysOfWeek Monday, Tuesday, Wednesday, Thursday, Friday

    $config = New-ScheduledTaskSettingsSet `
        -ExecutionTimeLimit        (New-TimeSpan -Hours 2) `
        -RestartCount              2 `
        -RestartInterval           (New-TimeSpan -Minutes 5) `
        -StartWhenAvailable `
        -RunOnlyIfNetworkAvailable `
        -DontStopIfGoingOnBatteries

    $principal = New-ScheduledTaskPrincipal `
        -UserId    ($env:COMPUTERNAME + "\nathalia.vidal") `
        -LogonType Interactive `
        -RunLevel  Limited

    Register-ScheduledTask `
        -TaskName    $Nome `
        -Action      $acao `
        -Trigger     $gatilho `
        -Settings    $config `
        -Principal   $principal `
        -Description $Descricao `
        -Force | Out-Null

    $t    = Get-ScheduledTask -TaskName $Nome
    $info = Get-ScheduledTaskInfo -TaskName $Nome

    if ($info.NextRunTime) {
        $proxima = $info.NextRunTime.ToString("dd/MM/yyyy HH:mm")
    } else {
        $proxima = "N/D"
    }

    Write-Host ("  [OK] " + $Nome) -ForegroundColor Green
    Write-Host ("       Horario     : " + $Horario)
    Write-Host ("       Proximo run : " + $proxima)
    Write-Host ("       Estado      : " + $t.State)
    Write-Host  "       Retry       : 2x com intervalo de 5 min em caso de falha"
    Write-Host  "       StartWhenAvailable: sim"
}

# ------------------------------------------------------------------------------
# Registro das tarefas
# ------------------------------------------------------------------------------
Write-Host ""
Write-Host "======================================================" -ForegroundColor Cyan
Write-Host "  Configurando Agendador de Tarefas - Radar Regulatorio"
Write-Host "======================================================" -ForegroundColor Cyan
Write-Host ""

Write-Host ("Tarefa 1 - Radar DOE (" + $HorarioDOE + "):")
Register-RadarTask `
    -Nome      "Radar DOE" `
    -Bat       ($Dir + "\rodar_doe.bat") `
    -Horario   $HorarioDOE `
    -Descricao "Radar DOE: coleta diaria de publicacoes do Diario Oficial do Estado de SP"

Write-Host ""
Write-Host ("Tarefa 2 - Radar DOE Retry (" + $HorarioRetry + "):")
Register-RadarTask `
    -Nome      "Radar DOE - Retry" `
    -Bat       ($Dir + "\rodar_doe_retry.bat") `
    -Horario   $HorarioRetry `
    -Descricao ("Radar DOE: retry caso nenhum ato tenha sido publicado as " + $HorarioDOE)

Write-Host ""
Write-Host ("Tarefa 3 - Radar Fontes Regulatorias (" + $HorarioFontes + "):")
Register-RadarTask `
    -Nome      "Radar Fontes Regulatorias" `
    -Bat       ($Dir + "\rodar_fontes.bat") `
    -Horario   $HorarioFontes `
    -Descricao "Radar Fontes: coleta diaria de publicacoes em CETESB, ANA, ARSESP, CONAMA e outros"

# ------------------------------------------------------------------------------
# Instrucoes finais
# ------------------------------------------------------------------------------
Write-Host ""
Write-Host "======================================================" -ForegroundColor Green
Write-Host "  Configuracao concluida com sucesso!" -ForegroundColor Green
Write-Host "======================================================" -ForegroundColor Green
Write-Host ""
Write-Host "Observacoes importantes:"
Write-Host  "  - As tarefas rodam com o usuario nathalia.vidal (Interactive)."
Write-Host  "  - Se o computador estiver desligado no horario, executa ao ligar"
Write-Host  "    (StartWhenAvailable ativo)."
Write-Host  "  - Logs separados: doe_YYYY-MM-DD.log e fontes_YYYY-MM-DD.log"
Write-Host ""
Write-Host "Outros comandos uteis:"
Write-Host ""
Write-Host "  Ver tarefas registradas:"
Write-Host "    Get-ScheduledTask | Where-Object TaskName -like 'Radar*' | Format-Table"
Write-Host ""
Write-Host "  Abrir Agendador de Tarefas (interface grafica):"
Write-Host "    taskschd.msc"
Write-Host ""
Write-Host "  Remover tarefas antigas (se existirem):"
Write-Host "    Unregister-ScheduledTask 'Radar Regulatorio' -Confirm:`$false -ErrorAction SilentlyContinue"
Write-Host "    Unregister-ScheduledTask 'Radar Regulatorio - Retry DOE' -Confirm:`$false -ErrorAction SilentlyContinue"
Write-Host ""
Write-Host "  Remover novas tarefas:"
Write-Host "    Unregister-ScheduledTask 'Radar DOE' -Confirm:`$false"
Write-Host "    Unregister-ScheduledTask 'Radar DOE - Retry' -Confirm:`$false"
Write-Host "    Unregister-ScheduledTask 'Radar Fontes Regulatorias' -Confirm:`$false"
Write-Host ""
Write-Host "  Alterar horarios:"
Write-Host "    .\configurar_agendamento.ps1 -HorarioDOE 07:30 -HorarioRetry 08:30 -HorarioFontes 08:00"
Write-Host ""
