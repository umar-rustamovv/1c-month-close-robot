# Автозапуск закрытия месяца через Планировщик задач Windows.
#
#   # по умолчанию: каждый день в 00:00 ПО ТАШКЕНТУ
#   powershell -ExecutionPolicy Bypass -File tools\setup_schedule.ps1
#
#   # другое время (тоже по Ташкенту)
#   powershell -ExecutionPolicy Bypass -File tools\setup_schedule.ps1 -Time 07:00
#
#   # убрать автозапуск
#   powershell -ExecutionPolicy Bypass -File tools\setup_schedule.ps1 -Remove
#
# ВРЕМЯ ЗАДАЁТСЯ ПО ТАШКЕНТУ, а Планировщик живёт по часам сервера. У
# сервера пояс может быть другим (у daily report он отставал от Ташкента
# на 12 часов), поэтому время пересчитывается: «00:00 Ташкент = ЧЧ:ММ по
# часам сервера» — скрипт это напишет.
#
# ВАЖНО: задача ставится как «выполнять только при входе пользователя».
# Служба Windows живёт в сеансе 0, где нет рабочего стола, — тонкий клиент
# 1С там не открывается. Сеанс должен оставаться залогиненным: RDP закрывать
# ярлыком «Disconnect - close month» (tools\setup_server_awake.ps1),
# а не «Выйти из системы».

param(
    [string]$Time = "00:00",
    # Windows-имя пояса Ташкента (UTC+5, без перехода на летнее время)
    [string]$TimeZone = "West Asia Standard Time",
    [switch]$Remove
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$taskName = "CloseMonth1C"

if ($Remove) {
    if (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue) {
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
        Write-Output "Задача '$taskName' удалена."
    } else {
        Write-Output "Задачи '$taskName' нет."
    }
    exit 0
}

$runner = Join-Path $root "run_close_month.cmd"
if (-not (Test-Path $runner)) { throw "Не найден $runner" }

# ── Ташкент → часы сервера ────────────────────────────────────────────
$wanted = [datetime]::ParseExact($Time, "HH:mm", [Globalization.CultureInfo]::InvariantCulture)
$tz = [TimeZoneInfo]::FindSystemTimeZoneById($TimeZone)
$nowThere = [TimeZoneInfo]::ConvertTimeFromUtc([datetime]::UtcNow, $tz)
$there = [datetime]::SpecifyKind($nowThere.Date.AddHours($wanted.Hour).AddMinutes($wanted.Minute), "Unspecified")
$local = [TimeZoneInfo]::ConvertTimeToUtc($there, $tz).ToLocalTime()
$localTime = $local.ToString("HH:mm")
Write-Output ("{0} по Ташкенту = {1} по часам сервера (пояс сервера: {2})" -f $Time, $localTime, [TimeZoneInfo]::Local.DisplayName)

# --scheduled: перед запуском 1С прогон сам переводит сессию на консоль,
# если она показывается через RDP (свёрнутое окно RDP «гасит» отрисовку, и
# 1С не нажимается). Ручной запуск этого не делает — не выкидывает из RDP.
$action = New-ScheduledTaskAction -Execute $runner -Argument "--scheduled" -WorkingDirectory $root
$trigger = New-ScheduledTaskTrigger -Daily -At $local
# Highest: tscon у ограниченного токена может получить «Отказано в доступе».
$principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Highest
# Без автоповторов при сбое: закрытие месяца повторно само не гоняем —
# ошибка придёт в Telegram. Лимит 6 часов — с запасом к RUN_TIMEOUT_MIN.
# IgnoreNew — если прошлый прогон ещё идёт, новый не стартует.
$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable `
    -MultipleInstances IgnoreNew `
    -ExecutionTimeLimit (New-TimeSpan -Hours 6)

Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger `
    -Settings $settings -Principal $principal -Force `
    -Description "1С: Закрытие месяца → Выполнить операции. Каждый день в $Time по Ташкенту ($localTime по часам сервера)" | Out-Null

Write-Output "Задача '$taskName' создана: каждый день в $Time по Ташкенту."
Write-Output "Проверить сейчас:  Start-ScheduledTask -TaskName $taskName"
Write-Output "Логи прогонов:     $root\logs\close_*.log"
