# Сервер «всегда на готове» для закрытия месяца. Запускать НА СЕРВЕРЕ, в
# том RDP-сеансе, где работает робот (его вызывает install_on_server.ps1):
#
#     powershell -ExecutionPolicy Bypass -File tools\setup_server_awake.ps1
#
# Делает (только для этого проекта, чужие задачи/ярлыки не трогает):
#   1. питание: не засыпать, не гибернировать, не гасить экран;
#   2. заставка и блокировка экрана — выключены для этого пользователя
#      (экран блокировки — другой рабочий стол, 1С на нём не нажимается);
#   3. ярлык на рабочем столе «Disconnect - close month»: выход из RDP с
#      переводом сессии на консоль (рабочий стол остаётся живым);
#   4. задача CloseMonth1C_KeepAwake — сторож tools\keep_awake.py: при входе
#      пользователя и каждые 10 минут (второй экземпляр сам выходит). Не даёт
#      уснуть и, если RDP закрыли крестиком, сам переводит сессию на консоль;
#   5. задача CloseMonth1C_Bot — Telegram-бот (bot.py): кнопки «Закрыть месяц»,
#      «Стоп» (резко: прогон и его 1С), «Статус». Так же: при входе и каждые
#      10 минут, второй экземпляр сам выходит.

param(
    [string]$Python = "python"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$taskName = "CloseMonth1C_KeepAwake"

Write-Output "--- 1. Питание: без сна и без гашения экрана"
foreach ($args_ in @(
        @("/change", "standby-timeout-ac", "0"), @("/change", "standby-timeout-dc", "0"),
        @("/change", "hibernate-timeout-ac", "0"), @("/change", "hibernate-timeout-dc", "0"),
        @("/change", "monitor-timeout-ac", "0"), @("/change", "monitor-timeout-dc", "0"))) {
    & powercfg @args_ 2>$null | Out-Null
}
& powercfg /hibernate off 2>$null | Out-Null
Write-Output "    готово (powercfg)"

Write-Output "--- 2. Заставка и блокировка экрана: выкл."
$cp = "HKCU:\Control Panel\Desktop"
Set-ItemProperty -Path $cp -Name ScreenSaveActive -Value "0"
Set-ItemProperty -Path $cp -Name ScreenSaveTimeOut -Value "0"
Set-ItemProperty -Path $cp -Name ScreenSaverIsSecure -Value "0"
Write-Output "    готово для $env:USERNAME"

Write-Output "--- 3. Ярлык «Disconnect - close month»"
$cmdPath = Join-Path $root "disconnect.cmd"
$cmd = @"
@echo off
rem Exit RDP but keep the desktop alive: the session moves to the server console.
rem 1C and the month-close robot keep working. Reconnect by RDP as usual.
tscon %SESSIONNAME% /dest:console
"@
Set-Content -Path $cmdPath -Value $cmd -Encoding ASCII
# Имя ярлыка — латиницей: на сервере с английской Windows WScript.Shell
# сохраняет ярлык через ANSI-кодировку, кириллица превращается в «???», и
# Save() падает (ЖИВЬЁМ 02.12.2026). Ярлык — удобство, не условие работы:
# его сбой установку не останавливает.
try {
    $desktop = [Environment]::GetFolderPath("Desktop")
    $linkPath = Join-Path $desktop "Disconnect - close month.lnk"
    $shell = New-Object -ComObject WScript.Shell
    $link = $shell.CreateShortcut($linkPath)
    $link.TargetPath = $cmdPath
    $link.WorkingDirectory = $root
    $link.IconLocation = "shell32.dll,27"
    $link.Description = "Exit RDP but keep the desktop alive (month-close robot)"
    $link.Save()
    Write-Output "    $linkPath"
} catch {
    Write-Warning "Ярлык не создан ($($_.Exception.Message)). Выйти с сохранением стола можно и так: $cmdPath"
}

Write-Output "--- 4. Сторож $taskName"
$py = (Get-Command $Python -ErrorAction Stop).Source
$pyw = Join-Path (Split-Path $py) "pythonw.exe"
if (-not (Test-Path $pyw)) { $pyw = $py }
$script = Join-Path $root "tools\keep_awake.py"
$action = New-ScheduledTaskAction -Execute $pyw -Argument "`"$script`"" -WorkingDirectory $root
$atLogon = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
$every10 = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) `
    -RepetitionInterval (New-TimeSpan -Minutes 10) -RepetitionDuration (New-TimeSpan -Days 3650)
# Highest: tscon (перевод сессии на консоль) у ограниченного токена может
# получить «Отказано в доступе».
$principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Highest
$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable `
    -MultipleInstances IgnoreNew -ExecutionTimeLimit ([TimeSpan]::Zero)
function Stop-OwnScript([string]$scriptPath) {
    # Обновление: старый процесс держит старый код — гасим только ЭТОТ скрипт
    # ЭТОГО проекта (по полному пути в командной строке), чужие python не трогаем.
    Get-CimInstance Win32_Process -Filter "Name='python.exe' OR Name='pythonw.exe'" |
        Where-Object { $_.CommandLine -and $_.CommandLine.ToLower().Contains($scriptPath.ToLower()) } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
}

Register-ScheduledTask -TaskName $taskName -Action $action -Trigger @($atLogon, $every10) `
    -Settings $settings -Principal $principal -Force `
    -Description "Закрытие месяца: сервер не спит, RDP-крестик → консоль (tools\keep_awake.py)" | Out-Null
Stop-OwnScript $script
Start-ScheduledTask -TaskName $taskName
Write-Output "    задача создана и запущена; лог: $root\logs\keep_awake.log"

Write-Output "--- 5. Telegram-бот CloseMonth1C_Bot (кнопки «Закрыть месяц» / «Стоп» / «Статус»)"
$botScript = Join-Path $root "bot.py"
$botAction = New-ScheduledTaskAction -Execute $pyw -Argument "`"$botScript`"" -WorkingDirectory $root
$botAtLogon = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
$botEvery10 = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) `
    -RepetitionInterval (New-TimeSpan -Minutes 10) -RepetitionDuration (New-TimeSpan -Days 3650)
Register-ScheduledTask -TaskName "CloseMonth1C_Bot" -Action $botAction -Trigger @($botAtLogon, $botEvery10) `
    -Settings $settings -Principal $principal -Force `
    -Description "Закрытие месяца: Telegram-бот, запуск/стоп с телефона (bot.py)" | Out-Null
Stop-OwnScript $botScript
Start-ScheduledTask -TaskName "CloseMonth1C_Bot"
Write-Output "    бот запущен; лог: $root\logs\bot.log. В группе или в личке боту: /menu"

Write-Output ""
Write-Output "Сейчас:"
$env:PYTHONIOENCODING = "utf-8"
& $py (Join-Path $root "tools\keep_awake.py") --once
