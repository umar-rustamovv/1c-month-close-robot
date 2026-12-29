# Сборка комплекта «Закрытие месяца» для сервера.
#
#     powershell -ExecutionPolicy Bypass -File tools\deploy_to_server.ps1 -Zip
#     powershell -ExecutionPolicy Bypass -File tools\deploy_to_server.ps1 -Target \\СЕРВЕР\c$\close-month
#
# В комплекте НЕТ .env — только .env.example: это настройки с этой машины
# (адрес базы, Telegram, ожидания), но с ПУСТЫМИ 1c_login / 1c_password.
# Так обновление можно распаковывать поверх рабочей папки на сервере:
# серверный .env с логином/паролем не затирается. Первый запуск
# tools\install_on_server.ps1 сам создаст .env и спросит логин/пароль 1С.
# Не копируются logs\, out\, __pycache__.

param(
    [string]$Target,
    [switch]$Zip
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$exclude = @("logs", "out", "__pycache__", ".git")

function New-Package {
    $stage = Join-Path $env:TEMP "close-month-deploy"
    if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
    New-Item -ItemType Directory -Path $stage | Out-Null

    robocopy $root $stage /E /XD $exclude /XF "*.pyc" "*.zip" ".env" ".own_1c_pid" ".close_month.lock" "last_dump.txt" /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "robocopy завершился с кодом $LASTEXITCODE" }

    # .env.example = текущий .env без логина/пароля 1С.
    $envFile = Join-Path $root ".env"
    if (Test-Path $envFile) {
        $lines = [IO.File]::ReadAllLines($envFile, [Text.Encoding]::UTF8) | ForEach-Object {
            if ($_ -match '^1c_login=') { '1c_login=' }
            elseif ($_ -match '^1c_password=') { '1c_password=' }
            else { $_ }
        }
        [IO.File]::WriteAllLines((Join-Path $stage ".env.example"), [string[]]$lines, (New-Object Text.UTF8Encoding($false)))
    }
    return $stage
}

$stage = New-Package
Write-Output "Собрал комплект: $stage (без .env; логин/пароль 1С спросит install_on_server.ps1)"

if ($Zip) {
    $zipPath = Join-Path $root ("close-month_{0:yyyyMMdd_HHmm}.zip" -f (Get-Date))
    if (Test-Path $zipPath) { Remove-Item $zipPath -Force }
    Compress-Archive -Path (Join-Path $stage "*") -DestinationPath $zipPath
    Write-Output "Архив: $zipPath"
    exit 0
}

if (-not $Target) { throw "Укажи -Target (куда копировать) или -Zip" }
if (-not (Test-Path $Target)) { New-Item -ItemType Directory -Path $Target -Force | Out-Null }
robocopy $stage $Target /E /NFL /NDL /NJH /NJS /NP | Out-Null
if ($LASTEXITCODE -ge 8) { throw "robocopy завершился с кодом $LASTEXITCODE" }
Write-Output "Скопировано в $Target. На сервере: powershell -ExecutionPolicy Bypass -File $Target\tools\install_on_server.ps1"
