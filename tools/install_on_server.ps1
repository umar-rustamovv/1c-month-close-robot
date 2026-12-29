# Установка / обновление на сервере. Запускать НА СЕРВЕРЕ, в том сеансе
# (RDP), под которым будет работать 1С:
#
#     powershell -ExecutionPolicy Bypass -File tools\install_on_server.ps1
#
# Делает: создаёт .env из .env.example (если .env ещё нет) и спрашивает
# логин/пароль 1С, если они пустые; проверяет Python и 1С, ставит
# зависимости, прогоняет проверку настроек и ставит автозапуск — каждый
# день в 00:00 по Ташкенту (другое время: -Time 07:00; без автозапуска:
# -NoSchedule). Повторный запуск (обновление) .env не трогает.

param(
    [string]$Python = "python",
    [string]$Time = "00:00",
    [switch]$NoSchedule,
    [switch]$SkipDeps
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

Write-Output "=== 0/4 .env: логин и пароль 1С ==="
$envFile = Join-Path $root ".env"
$example = Join-Path $root ".env.example"
if (-not (Test-Path $envFile)) {
    if (-not (Test-Path $example)) { throw "Нет ни .env, ни .env.example в $root" }
    Copy-Item $example $envFile
    Write-Output "создал .env из .env.example"
}
$lines = [IO.File]::ReadAllLines($envFile, [Text.Encoding]::UTF8)

# Обновление: новые настройки из .env.example (которых в серверном .env ещё
# нет) дописываем в конец. Уже заданные значения не трогаем.
if (Test-Path $example) {
    $haveKeys = @{}
    foreach ($l in $lines) { if ($l -match '^([^#=\s][^=]*)=') { $haveKeys[$matches[1].Trim()] = $true } }
    $added = @()
    foreach ($l in [IO.File]::ReadAllLines($example, [Text.Encoding]::UTF8)) {
        if ($l -match '^([^#=\s][^=]*)=' -and -not $haveKeys.ContainsKey($matches[1].Trim())) {
            $added += $l
            $haveKeys[$matches[1].Trim()] = $true
        }
    }
    if ($added.Count) {
        $lines = @($lines) + @("", "# добавлено при обновлении $(Get-Date -Format 'dd.MM.yyyy')") + $added
        [IO.File]::WriteAllLines($envFile, [string[]]$lines, (New-Object Text.UTF8Encoding($false)))
        Write-Output ("дописал новые настройки: " + (($added | ForEach-Object { ($_ -split '=', 2)[0] }) -join ", "))
    }
}

$login =($lines | Where-Object { $_ -match '^1c_login=' } | Select-Object -First 1) -replace '^1c_login=', ''
$pass = ($lines | Where-Object { $_ -match '^1c_password=' } | Select-Object -First 1) -replace '^1c_password=', ''
if (-not $login.Trim() -or -not $pass.Trim()) {
    Write-Output "В .env нет логина/пароля 1С — введи пользователя 1С, под которым робот закрывает месяц."
    $login = (Read-Host "Логин 1С").Trim()
    $secure = Read-Host "Пароль 1С" -AsSecureString
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
    try { $pass = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
    if (-not $login -or -not $pass) { throw "Логин и пароль 1С обязательны." }
    $hasLogin = $false; $hasPass = $false
    $lines = $lines | ForEach-Object {
        if ($_ -match '^1c_login=') { $hasLogin = $true; "1c_login=$login" }
        elseif ($_ -match '^1c_password=') { $hasPass = $true; "1c_password=$pass" }
        else { $_ }
    }
    if (-not $hasLogin) { $lines = @("1c_login=$login") + $lines }
    if (-not $hasPass) { $lines = @("1c_password=$pass") + $lines }
    [IO.File]::WriteAllLines($envFile, [string[]]$lines, (New-Object Text.UTF8Encoding($false)))
    Write-Output "логин/пароль записаны в .env"
} else {
    Write-Output "уже заданы (пользователь $login) — не трогаю"
}

Write-Output "`n=== 1/4 Python ==="
$version = & $Python --version 2>&1
if ($LASTEXITCODE -ne 0) { throw "Python не найден. Поставь Python 3.11+ и добавь в PATH." }
Write-Output $version

Write-Output "`n=== 2/4 Зависимости ==="
if ($SkipDeps) {
    Write-Output "пропущено (-SkipDeps)"
} else {
    & $Python -m pip install --disable-pip-version-check -q -r requirements.txt
    if ($LASTEXITCODE -ne 0) { throw "pip install не прошёл" }
    Write-Output "установлены"
}

Write-Output "`n=== 3/4 Проверка настроек ==="
$env:PYTHONIOENCODING = "utf-8"
& $Python tools\check_setup.py
if ($LASTEXITCODE -ne 0) {
    Write-Warning "Проверка нашла замечания (см. выше) — поправь .env (логин/пароль 1С!) и запусти проверку ещё раз: python tools\check_setup.py"
}

Write-Output "`n=== 4/4 Автозапуск и сторож ==="
if ($NoSchedule) {
    Write-Output "не ставлю (-NoSchedule). Поставить позже:"
    Write-Output "    powershell -ExecutionPolicy Bypass -File tools\setup_schedule.ps1"
    Write-Output "    powershell -ExecutionPolicy Bypass -File tools\setup_server_awake.ps1"
} else {
    & (Join-Path $PSScriptRoot "setup_schedule.ps1") -Time $Time
    Write-Output ""
    & (Join-Path $PSScriptRoot "setup_server_awake.ps1") -Python $Python
}

Write-Output @"

Готово. Дальше:
  1) пробный прогон БЕЗ нажатия «Выполнить операции»:
         python close_month.py --dry-run
  2) полный прогон прямо сейчас (как ночью):
         Start-ScheduledTask -TaskName CloseMonth1C
     или  run_close_month.cmd
  * сеанс должен оставаться залогиненным: НЕ «Выйти из системы». Уходя с
    сервера — ярлык «Disconnect - close month» (или просто крестик:
    сторож сам переведёт сессию на консоль за полминуты);
  * логи: logs\close_*.log, сторож: logs\keep_awake.log, картинки окна 1С: out\
"@
