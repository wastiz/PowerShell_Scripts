<#
.SYNOPSIS
    Анализ и очистка диска на ноутбуке пользователя: temp, кэш Teams, временные файлы Outlook,
    кэш браузеров, дампы, корзина, кэш Windows Update. Плюс отчёт о больших файлах пользователя.

.DESCRIPTION
    ПО УМОЛЧАНИЮ НИЧЕГО НЕ УДАЛЯЕТ — только показывает, сколько можно освободить.
    Удаление — только с -Clean. Сначала всегда запускай с -Clean -WhatIf.

    НИКОГДА не удаляет: Документы, Рабочий стол, Загрузки, OneDrive, PST/OST-файлы Outlook,
    профили пользователей. О них только сообщает в отчёте.

    Лучше запускать от администратора (иначе системные папки будут пропущены).

    Примеры (локально, на ноутбуке):
        .\Clear-UserDisk.ps1                                  # только отчёт
        .\Clear-UserDisk.ps1 -Clean -WhatIf                   # что БЫЛО БЫ удалено
        .\Clear-UserDisk.ps1 -Clean                           # очистка (пропустит, если Teams/Outlook открыты)
        .\Clear-UserDisk.ps1 -Clean -StopApps                 # закрыть Teams/Outlook/браузеры и очистить
        .\Clear-UserDisk.ps1 -Clean -IncludeRecycleBin -IncludeWindowsUpdate
        .\Clear-UserDisk.ps1 -UserName ivanov                 # профиль другого пользователя

    Удалённо (через WinRM, файл скрипта лежит у тебя):
        $code = Get-Content .\Clear-UserDisk.ps1 -Raw
        Invoke-Command -ComputerName PC01 -ScriptBlock ([scriptblock]::Create("& { $code }"))
        Invoke-Command -ComputerName PC01 -ScriptBlock ([scriptblock]::Create("& { $code } -Clean -WhatIf"))

    ВАЖНО: -StopApps закрывает Teams, Outlook и браузеры пользователя. Предупреди его заранее!
#>
[CmdletBinding(SupportsShouldProcess)]
param (
    # Чей профиль чистить. По умолчанию — тот, кто сейчас залогинен.
    [string]$UserName,

    # Без этого ключа — только отчёт
    [switch]$Clean,

    # Закрывать приложения (Teams, Outlook, браузеры), если они мешают очистке их кэша
    [switch]$StopApps,

    # Временные файлы удалять, только если они старше N дней (свежие могут быть нужны программам)
    [int]$OlderThanDays = 7,

    # Опциональные цели
    [switch]$IncludeRecycleBin,
    [switch]$IncludeWindowsUpdate,

    # Порог "старых" файлов в Загрузках для отчёта
    [int]$OldDownloadsDays = 90
)

# ==================== Вспомогательные функции ====================

# Файлы OneDrive "только в облаке" имеют атрибуты Offline / RecallOnDataAccess.
# Их размер НЕ занимает место на диске, поэтому не считаем их.
$CloudOnlyMask = 0x1000 -bor 0x400000

function Get-FolderSize {
    param([string[]]$Path, [int]$Days = 0)
    $cutoff = (Get-Date).AddDays(-$Days)
    $sum = (Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue |
        Where-Object {
            ($Days -eq 0 -or $_.LastWriteTime -lt $cutoff) -and
            -not ([int]$_.Attributes -band $CloudOnlyMask)
        } |
        Measure-Object -Property Length -Sum).Sum
    [long]$sum
}

function Clear-FolderContent {
    param([string]$Path, [int]$Days = 0)
    if ($Days -gt 0) {
        $cutoff = (Get-Date).AddDays(-$Days)
        Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt $cutoff } |
            Remove-Item -Force -Confirm:$false -ErrorAction SilentlyContinue
    }
    else {
        # Удаляем содержимое папки, саму папку оставляем
        Get-ChildItem -LiteralPath $Path -Force -ErrorAction SilentlyContinue |
            Remove-Item -Recurse -Force -Confirm:$false -ErrorAction SilentlyContinue
    }
    # Файлы, занятые программами, просто не удалятся — это нормально
}

function Close-Apps {
    param($Processes)
    foreach ($p in $Processes) {
        # Сначала вежливо (как нажать крестик), потом принудительно
        try { [void]$p.CloseMainWindow() } catch { }
    }
    $Processes | Wait-Process -Timeout 15 -ErrorAction SilentlyContinue
    $Processes | Where-Object { -not $_.HasExited } |
        Stop-Process -Force -Confirm:$false -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
}

function New-Row($Section, $Item, $Bytes, $Details) {
    [PSCustomObject]@{
        Section = $Section
        Item    = $Item
        SizeMB  = if ($null -ne $Bytes) { [math]::Round($Bytes / 1MB) } else { $null }
        Details = $Details
    }
}

function Get-FreeSpace {
    $d = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='$env:SystemDrive'"
    [PSCustomObject]@{ FreeGB = [math]::Round($d.FreeSpace / 1GB, 1); Pct = [math]::Round($d.FreeSpace / $d.Size * 100, 1) }
}

# ==================== Определяем пользователя и профиль ====================

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)

if (-not $UserName) { $UserName = (Get-CimInstance -ClassName Win32_ComputerSystem).UserName }
if (-not $UserName) { $UserName = "$env:USERDOMAIN\$env:USERNAME" }

$profilePath = $null
try {
    $sid = ([Security.Principal.NTAccount]$UserName).Translate([Security.Principal.SecurityIdentifier]).Value
    $profilePath = (Get-CimInstance -ClassName Win32_UserProfile -Filter "SID='$sid'").LocalPath
} catch { }
if (-not $profilePath) {
    $profilePath = Join-Path "$env:SystemDrive\Users" (($UserName -split '\\')[-1])
}
if (-not (Test-Path -LiteralPath $profilePath)) {
    throw "Профиль не найден: $profilePath (пользователь $UserName)"
}

$prof  = $profilePath
$local = Join-Path $prof 'AppData\Local'
$roam  = Join-Path $prof 'AppData\Roaming'

$before = Get-FreeSpace
New-Row 'Диск' "$env:SystemDrive (до)" $null "Свободно $($before.FreeGB) GB ($($before.Pct)%). Пользователь: $UserName, профиль: $prof. Админ: $isAdmin"

# ==================== Что можно чистить ====================

$targets = @(
    [PSCustomObject]@{ Name = 'Temp пользователя'; Days = $OlderThanDays; Apps = @(); Admin = $false; Switch = $null
        Paths = @("$local\Temp") }

    [PSCustomObject]@{ Name = 'Teams (новый) — кэш'; Days = 0; Apps = @('ms-teams'); Admin = $false; Switch = $null
        Paths = @("$local\Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams") }

    [PSCustomObject]@{ Name = 'Teams (классический) — кэш'; Days = 0; Apps = @('Teams'); Admin = $false; Switch = $null
        Paths = @('Application Cache\Cache', 'blob_storage', 'Cache', 'Code Cache', 'databases', 'GPUCache',
                  'IndexedDB', 'Local Storage', 'tmp', 'Service Worker\CacheStorage' |
                  ForEach-Object { Join-Path "$roam\Microsoft\Teams" $_ }) }

    [PSCustomObject]@{ Name = 'Outlook — временные вложения'; Days = 0; Apps = @('OUTLOOK'); Admin = $false; Switch = $null
        Paths = @("$local\Microsoft\Windows\INetCache\Content.Outlook") }

    [PSCustomObject]@{ Name = 'Edge — кэш'; Days = 0; Apps = @('msedge'); Admin = $false; Switch = $null
        Paths = @('Cache', 'Code Cache', 'GPUCache' | ForEach-Object { "$local\Microsoft\Edge\User Data\*\$_" }) }

    [PSCustomObject]@{ Name = 'Chrome — кэш'; Days = 0; Apps = @('chrome'); Admin = $false; Switch = $null
        Paths = @('Cache', 'Code Cache', 'GPUCache' | ForEach-Object { "$local\Google\Chrome\User Data\*\$_" }) }

    [PSCustomObject]@{ Name = 'Дампы падений программ'; Days = 0; Apps = @(); Admin = $false; Switch = $null
        Paths = @("$local\CrashDumps") }

    [PSCustomObject]@{ Name = 'Temp Windows'; Days = $OlderThanDays; Apps = @(); Admin = $true; Switch = $null
        Paths = @("$env:SystemRoot\Temp") }

    [PSCustomObject]@{ Name = 'Отчёты об ошибках Windows (WER)'; Days = 0; Apps = @(); Admin = $true; Switch = $null
        Paths = @("$env:ProgramData\Microsoft\Windows\WER\ReportArchive", "$env:ProgramData\Microsoft\Windows\WER\ReportQueue") }

    [PSCustomObject]@{ Name = 'Корзина (все пользователи)'; Days = 0; Apps = @(); Admin = $true; Switch = 'IncludeRecycleBin'
        Paths = @("$env:SystemDrive\`$Recycle.Bin\*") }

    [PSCustomObject]@{ Name = 'Кэш загрузок Windows Update'; Days = 0; Apps = @(); Admin = $true; Switch = 'IncludeWindowsUpdate'
        Paths = @("$env:SystemRoot\SoftwareDistribution\Download") }
)

$enabledSwitches = @{ IncludeRecycleBin = $IncludeRecycleBin.IsPresent; IncludeWindowsUpdate = $IncludeWindowsUpdate.IsPresent }
$totalCleanable = 0
$totalFreed     = 0

foreach ($t in $targets) {
    # Раскрываем пути (там могут быть * для профилей браузеров)
    $paths = @(foreach ($p in $t.Paths) {
        Get-Item -Path $p -Force -ErrorAction SilentlyContinue | Where-Object PSIsContainer | ForEach-Object FullName
    })
    if (-not $paths) { continue }

    $size = Get-FolderSize -Path $paths -Days $t.Days
    if ($size -lt 1MB) { continue }

    $ageNote = if ($t.Days -gt 0) { " (файлы старше $($t.Days) дн.)" } else { '' }
    $optIn   = [bool]$t.Switch
    $enabled = (-not $optIn) -or $enabledSwitches[$t.Switch]

    if ($t.Admin -and -not $isAdmin) {
        New-Row 'Очистка' $t.Name $size "Пропущено: нужны права администратора$ageNote"
        continue
    }

    # ---------- Режим отчёта ----------
    if (-not $Clean) {
        if ($enabled) {
            $totalCleanable += $size
            New-Row 'Очистка' $t.Name $size "Можно очистить$ageNote"
        }
        else {
            New-Row 'Очистка' $t.Name $size "Можно очистить с ключом -$($t.Switch)"
        }
        continue
    }

    # ---------- Режим очистки ----------
    if (-not $enabled) {
        New-Row 'Очистка' $t.Name $size "Пропущено: добавь -$($t.Switch)"
        continue
    }

    if ($t.Apps) {
        $running = @(Get-Process -Name $t.Apps -ErrorAction SilentlyContinue)
        if ($running) {
            $names = ($running.Name | Sort-Object -Unique) -join ', '
            if ($StopApps -and $PSCmdlet.ShouldProcess($names, 'Закрыть приложение')) {
                Close-Apps $running
            }
            else {
                New-Row 'Очистка' $t.Name $size "Пропущено: запущено $names. Закрой или используй -StopApps"
                continue
            }
        }
    }

    if ($PSCmdlet.ShouldProcess("$($t.Name): $([math]::Round($size / 1MB)) MB", 'Очистить')) {
        if ($t.Switch -eq 'IncludeWindowsUpdate') {
            Stop-Service -Name wuauserv, bits -Force -ErrorAction SilentlyContinue
        }

        foreach ($p in $paths) { Clear-FolderContent -Path $p -Days $t.Days }

        if ($t.Switch -eq 'IncludeWindowsUpdate') {
            Start-Service -Name bits, wuauserv -ErrorAction SilentlyContinue
        }

        $freed = [math]::Max(0, $size - (Get-FolderSize -Path $paths -Days $t.Days))
        $totalFreed += $freed
        New-Row 'Очистка' $t.Name $freed "Очищено$ageNote (занятые файлы пропущены)"
    }
    else {
        New-Row 'Очистка' $t.Name $size "WhatIf: было бы очищено$ageNote"
    }
}

# ==================== Отчёт по файлам пользователя (только чтение!) ====================

foreach ($f in 'Desktop', 'Documents', 'Downloads', 'Pictures', 'Videos', 'Music') {
    $p = Join-Path $prof $f
    if (Test-Path -LiteralPath $p) {
        $s = Get-FolderSize -Path $p
        if ($s -gt 100MB) { New-Row 'Файлы пользователя' $f $s 'Личные файлы — НЕ удалять, только обсудить с пользователем' }
    }
}

Get-ChildItem -LiteralPath $prof -Directory -Filter 'OneDrive*' -Force -ErrorAction SilentlyContinue | ForEach-Object {
    $s = Get-FolderSize -Path $_.FullName
    if ($s -gt 100MB) {
        New-Row 'Файлы пользователя' $_.Name $s 'Занято на диске (без "только в облаке"). Можно освободить: ПКМ → "Освободить место" в OneDrive'
    }
}

$oldDl = Get-FolderSize -Path (Join-Path $prof 'Downloads') -Days $OldDownloadsDays
if ($oldDl -gt 100MB) {
    New-Row 'Файлы пользователя' "Загрузки старше $OldDownloadsDays дн." $oldDl 'Предложи пользователю разобрать'
}

# Один проход по всему профилю: большие файлы и PST
$allFiles = Get-ChildItem -LiteralPath $prof -Recurse -File -Force -ErrorAction SilentlyContinue |
    Where-Object { -not ([int]$_.Attributes -band $CloudOnlyMask) }

foreach ($ost in $allFiles | Where-Object Extension -eq '.ost') {
    New-Row 'Outlook' $ost.FullName $ost.Length 'OST = кэш почтового ящика. НЕ удалять вручную. Уменьшить: в Outlook настройка "Сохранять почту в автономном режиме" (например, 6–12 мес.)'
}
foreach ($pst in $allFiles | Where-Object Extension -eq '.pst') {
    New-Row 'Outlook' $pst.FullName $pst.Length 'PST = личный архив почты. НЕ удалять!'
}

$allFiles |
    Where-Object { $_.Length -gt 200MB -and $_.Extension -notin '.ost', '.pst' } |
    Sort-Object Length -Descending |
    Select-Object -First 15 |
    ForEach-Object { New-Row 'Большие файлы' $_.FullName.Replace($prof, '~') $_.Length "Изменён: $($_.LastWriteTime.ToString('dd.MM.yyyy'))" }

# Старые профили других пользователей
Get-CimInstance -ClassName Win32_UserProfile |
    Where-Object { -not $_.Special -and $_.LocalPath -ne $prof -and $_.LastUseTime -and $_.LastUseTime -lt (Get-Date).AddDays(-90) } |
    ForEach-Object {
        New-Row 'Старые профили' $_.LocalPath $null "Не использовался с $($_.LastUseTime.ToString('dd.MM.yyyy')). Удалять ТОЛЬКО через Параметры системы → Профили пользователей, не папку вручную"
    }

# ==================== Итог ====================

$after = Get-FreeSpace
if ($Clean) {
    New-Row 'Диск' "$env:SystemDrive (после)" $totalFreed "Освобождено ~$([math]::Round($totalFreed / 1MB)) MB. Свободно $($after.FreeGB) GB ($($after.Pct)%)"
}
else {
    New-Row 'Диск' 'Итого' $totalCleanable 'Можно освободить без опциональных целей. Запусти с -Clean -WhatIf, затем -Clean'
}