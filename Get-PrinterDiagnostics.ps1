<#
.SYNOPSIS
    Диагностика проблем с принтерами: "не вижу принтер", "не печатает", "очередь зависла".

.DESCRIPTION
    Подключение:   . .\Get-PrinterDiagnostics.ps1

    Примеры:
        Get-PrinterDiagnostics | Format-Table -AutoSize -Wrap
        Get-PrinterDiagnostics -ComputerName PC01 | Format-Table -AutoSize -Wrap
        Get-PrinterDiagnostics -ComputerName PC01 -PrinterName '*HP*' | Where-Object Status -ne 'OK'

        Repair-PrintSpooler -ComputerName PC01 -WhatIf     # что будет сделано
        Repair-PrintSpooler -ComputerName PC01             # спросит подтверждение

    Что проверяется:
      1. Служба Print Spooler (запущена? автозапуск?)
      2. Залежавшиеся файлы в папке spool\PRINTERS
      3. Сетевые принтеры ИМЕННО ЗАЛОГИНЕННОГО ПОЛЬЗОВАТЕЛЯ (из его ветки реестра).
         Важно: сетевые принтеры (\\server\printer) подключаются на пользователя, поэтому
         если ты зашёл на ПК под своей админской учёткой, ты их НЕ увидишь через Get-Printer.
      4. Доступен ли принт-сервер и существует ли на нём такая очередь (проверка идёт с ТВОЕГО ПК)
      5. Принтер по умолчанию у пользователя и режим "Windows управляет принтером по умолчанию"
      6. Локально установленные принтеры: статус, драйвер, порт
      7. Для TCP/IP-портов: пингуется ли принтер и открыт ли порт печати (9100 и т.п.)
      8. Зависшие задания в очереди
      9. Ошибки в журнале PrintService/Admin за последние сутки
     10. Политика Point and Print (почему пользователь не может сам поставить драйвер)

    Для удалённых машин нужен WinRM и права администратора на ней.
#>

function Test-TcpPort {
    param([string]$HostName, [int]$Port, [int]$TimeoutMs = 1500)
    $client = [System.Net.Sockets.TcpClient]::new()
    try   { $client.ConnectAsync($HostName, $Port).Wait($TimeoutMs) -and $client.Connected }
    catch { $false }
    finally { $client.Dispose() }
}

function Get-PrinterDiagnostics {
    [CmdletBinding()]
    param (
        [string]$ComputerName = 'localhost',

        # Фильтр по имени принтера, можно с * : '*HP*'
        [string]$PrinterName = '*',

        # За сколько часов смотреть журнал ошибок печати
        [int]$EventLogHours = 24
    )

    # ---------- Эта часть выполняется НА ДИАГНОСТИРУЕМОМ ПК ----------
    $remoteScript = {
        param($PrinterName, $EventLogHours)

        $findings = [System.Collections.Generic.List[object]]::new()
        function Add-Finding($Check, $Status, $Details) {
            $findings.Add([PSCustomObject]@{ Check = $Check; Status = $Status; Details = $Details })
        }
        function Test-TcpPortInner([string]$HostName, [int]$Port, [int]$TimeoutMs = 1500) {
            $c = [System.Net.Sockets.TcpClient]::new()
            try { $c.ConnectAsync($HostName, $Port).Wait($TimeoutMs) -and $c.Connected } catch { $false } finally { $c.Dispose() }
        }

        $connections = @()

        # --- 1. Служба Spooler ---
        $spooler = Get-Service -Name Spooler -ErrorAction SilentlyContinue
        if (-not $spooler) {
            Add-Finding 'Spooler' 'FAIL' 'Служба Print Spooler не найдена'
        }
        elseif ($spooler.Status -ne 'Running') {
            Add-Finding 'Spooler' 'FAIL' "Служба Spooler: $($spooler.Status), автозапуск: $($spooler.StartType). Без неё принтеры не видны вообще."
        }
        else {
            $st = if ($spooler.StartType -ne 'Automatic') { 'WARN' } else { 'OK' }
            Add-Finding 'Spooler' $st "Running, автозапуск: $($spooler.StartType)"
        }

        # --- 2. Папка спулера ---
        $spoolDir = Join-Path $env:SystemRoot 'System32\spool\PRINTERS'
        $spoolFiles = @(Get-ChildItem -Path $spoolDir -File -ErrorAction SilentlyContinue)
        if ($spoolFiles.Count -gt 0) {
            $oldest = ($spoolFiles | Sort-Object LastWriteTime | Select-Object -First 1).LastWriteTime
            $ageMin = [math]::Round(((Get-Date) - $oldest).TotalMinutes)
            $st = if ($ageMin -gt 30) { 'WARN' } else { 'INFO' }
            Add-Finding 'Spool folder' $st "$($spoolFiles.Count) файл(ов) в очереди, самый старый $ageMin мин. назад. Если висит долго: Repair-PrintSpooler"
        }
        else {
            Add-Finding 'Spool folder' 'OK' 'Папка спулера пуста'
        }

        # --- 3. Залогиненный пользователь и его сетевые принтеры ---
        $user = (Get-CimInstance -ClassName Win32_ComputerSystem).UserName
        if (-not $user) {
            Add-Finding 'User' 'INFO' 'Сейчас никто не залогинен (или вход через RDP: тогда UserName пустой). Пользовательские принтеры не проверить.'
        }
        else {
            try {
                $sid = ([System.Security.Principal.NTAccount]$user).Translate([System.Security.Principal.SecurityIdentifier]).Value
                Add-Finding 'User' 'INFO' "$user ($sid)"

                $connKey = "Registry::HKEY_USERS\$sid\Printers\Connections"
                if (Test-Path $connKey) {
                    # Ключи выглядят как ,,printserver,PrinterShare
                    $connections = Get-ChildItem $connKey | ForEach-Object {
                        $parts = $_.PSChildName -split ','
                        [PSCustomObject]@{ Server = $parts[2]; Share = $parts[3]; Path = "\\$($parts[2])\$($parts[3])" }
                    }
                }

                if ($connections) {
                    Add-Finding 'User printers' 'INFO' ("Сетевые принтеры пользователя: " + (($connections | ForEach-Object Path) -join ', '))
                }
                else {
                    Add-Finding 'User printers' 'WARN' 'У пользователя НЕТ подключённых сетевых принтеров. Если должен быть: проверь GPO (gpresult /r) или подключи вручную.'
                }

                # Принтер по умолчанию
                $winKey = "Registry::HKEY_USERS\$sid\Software\Microsoft\Windows NT\CurrentVersion\Windows"
                $winProps = Get-ItemProperty -Path $winKey -ErrorAction SilentlyContinue
                if ($winProps) {
                    $default = if ($winProps.Device) { ($winProps.Device -split ',')[0] } else { '(не задан)' }
                    Add-Finding 'Default printer' 'INFO' "По умолчанию: $default"
                    if ($winProps.LegacyDefaultPrinterMode -ne 1) {
                        Add-Finding 'Default printer' 'INFO' 'Включено "Windows управляет принтером по умолчанию": принтер по умолчанию может "прыгать" на последний использованный.'
                    }
                }
            }
            catch {
                Add-Finding 'User' 'WARN' "Не удалось прочитать данные пользователя ${user}: $($_.Exception.Message)"
            }
        }

        # --- 4. Принтеры, видимые в системе ---
        if ($spooler -and $spooler.Status -eq 'Running') {
            $printers = @(Get-Printer -ErrorAction SilentlyContinue | Where-Object { $_.Name -like $PrinterName })

            if (-not $printers) {
                Add-Finding 'Printers' 'WARN' "Принтеров по фильтру '$PrinterName' не найдено (в контексте учётки, под которой запущен скрипт)"
            }

            foreach ($p in $printers) {
                $check = "Printer: $($p.Name)"
                $st = if ("$($p.PrinterStatus)" -in @('Normal', '0')) { 'OK' } else { 'WARN' }
                Add-Finding $check $st "Статус: $($p.PrinterStatus); драйвер: $($p.DriverName); порт: $($p.PortName); тип: $($p.Type)"

                # --- 5. Порт принтера ---
                $port = Get-PrinterPort -Name $p.PortName -ErrorAction SilentlyContinue
                if ($port -and $port.PrinterHostAddress) {
                    $addr = $port.PrinterHostAddress
                    $portNum = if ($port.PortNumber) { [int]$port.PortNumber } else { 9100 }
                    $ping = Test-Connection -ComputerName $addr -Count 1 -Quiet -ErrorAction SilentlyContinue
                    $tcp  = Test-TcpPortInner $addr $portNum

                    if ($tcp) {
                        Add-Finding $check 'OK' "Принтер $addr доступен по TCP $portNum (ping: $ping)"
                    }
                    elseif ($ping) {
                        Add-Finding $check 'WARN' "$addr пингуется, но порт $portNum закрыт: принтер занят/завис или порт настроен неправильно"
                    }
                    else {
                        Add-Finding $check 'FAIL' "$addr НЕ отвечает: выключен, нет сети, сменился IP или ошибка в адресе"
                    }
                }
                elseif ($p.PortName -like 'WSD*') {
                    Add-Finding $check 'INFO' 'WSD-порт: часто ведёт себя нестабильно. Если принтер "пропадает", лучше переставить на Standard TCP/IP порт.'
                }

                # --- 6. Задания в очереди ---
                $jobs = @(Get-PrintJob -PrinterName $p.Name -ErrorAction SilentlyContinue)
                if ($jobs) {
                    $stuck = $jobs | Where-Object {
                        "$($_.JobStatus)" -match 'Error|Blocked|Offline|PaperOut' -or
                        ((Get-Date) - $_.SubmittedTime).TotalMinutes -gt 15
                    }
                    if ($stuck) {
                        $list = ($stuck | ForEach-Object { "#$($_.Id) '$($_.DocumentName)' от $($_.UserName) [$($_.JobStatus)]" }) -join '; '
                        Add-Finding $check 'WARN' "Зависшие задания ($(@($stuck).Count)): $list"
                    }
                    else {
                        Add-Finding $check 'INFO' "В очереди $($jobs.Count) задание(й)"
                    }
                }
            }
        }

        # --- 7. Журнал событий печати ---
        try {
            $events = Get-WinEvent -FilterHashtable @{
                LogName   = 'Microsoft-Windows-PrintService/Admin'
                Level     = 2, 3   # 2 = Error, 3 = Warning
                StartTime = (Get-Date).AddHours(-$EventLogHours)
            } -MaxEvents 5 -ErrorAction Stop

            foreach ($e in $events) {
                $msg = ($e.Message -split "`n")[0]
                Add-Finding 'Event log' 'WARN' "$($e.TimeCreated.ToString('dd.MM HH:mm')) [ID $($e.Id)] $msg"
            }
        }
        catch {
            # Если событий нет, Get-WinEvent тоже кидает ошибку
            Add-Finding 'Event log' 'OK' "Ошибок печати за последние $EventLogHours ч. нет"
        }

        # --- 8. Point and Print ---
        $pnp = Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows NT\Printers\PointAndPrint' -ErrorAction SilentlyContinue
        if ($null -eq $pnp -or $pnp.RestrictDriverInstallationToAdministrators -ne 0) {
            Add-Finding 'Point and Print' 'INFO' 'Установка драйверов принтеров разрешена только админам (стандарт после PrintNightmare). Если пользователь подключает новый принтер и получает запрос админа, это причина.'
        }
        else {
            Add-Finding 'Point and Print' 'INFO' 'Пользователям разрешено ставить драйверы принтеров (RestrictDriverInstallationToAdministrators = 0)'
        }

        [PSCustomObject]@{ Findings = $findings; Connections = $connections }
    }

    # ---------- Запуск: локально или удалённо ----------
    $isLocal = $ComputerName -in @('localhost', '.', '127.0.0.1', $env:COMPUTERNAME)
    try {
        if ($isLocal) {
            $data = & $remoteScript $PrinterName $EventLogHours
        }
        else {
            if (-not (Test-Connection -ComputerName $ComputerName -Count 1 -Quiet -ErrorAction SilentlyContinue)) {
                Write-Warning "$ComputerName не отвечает на пинг, пробую всё равно через WinRM..."
            }
            $data = Invoke-Command -ComputerName $ComputerName -ScriptBlock $remoteScript `
                        -ArgumentList $PrinterName, $EventLogHours -ErrorAction Stop
        }
    }
    catch {
        [PSCustomObject]@{
            ComputerName = $ComputerName; Check = 'Connection'; Status = 'FAIL'
            Details = "Не удалось выполнить диагностику: $($_.Exception.Message)"
        }
        return
    }

    $results = @($data.Findings)

    # ---------- Проверка принт-серверов С ТВОЕГО ПК ----------
    # (делаем отсюда, а не с удалённого ПК, чтобы не упереться в проблему "double hop" с Kerberos)
    foreach ($c in @($data.Connections)) {
        $check = "Print server: $($c.Path)"
        if (-not (Test-TcpPort $c.Server 445)) {
            $results += [PSCustomObject]@{ Check = $check; Status = 'FAIL'; Details = "Сервер $($c.Server) недоступен по SMB (445)" }
            continue
        }
        try {
            $q = Get-Printer -ComputerName $c.Server -Name $c.Share -ErrorAction Stop
            $st = if ("$($q.PrinterStatus)" -in @('Normal', '0')) { 'OK' } else { 'WARN' }
            $results += [PSCustomObject]@{ Check = $check; Status = $st; Details = "Очередь на сервере есть, статус: $($q.PrinterStatus), заданий: $($q.JobCount)" }
        }
        catch {
            $results += [PSCustomObject]@{ Check = $check; Status = 'FAIL'; Details = "Сервер доступен, но очередь '$($c.Share)' не найдена или нет прав: $($_.Exception.Message)" }
        }
    }

    # Сортировка: сначала проблемы
    $order = @{ FAIL = 0; WARN = 1; INFO = 2; OK = 3 }
    $results |
        Sort-Object { $order[$_.Status] } |
        Select-Object @{ n = 'ComputerName'; e = { $ComputerName } }, Check, Status, Details
}


function Repair-PrintSpooler {
    <#
    .SYNOPSIS
        Классическое лечение зависшей печати: остановить Spooler, очистить очередь, запустить.
        ВНИМАНИЕ: удаляет ВСЕ задания в очереди на этом ПК. Спрашивает подтверждение.
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param (
        [string]$ComputerName = 'localhost'
    )

    $fix = {
        Stop-Service -Name Spooler -Force -ErrorAction Stop
        $dir = Join-Path $env:SystemRoot 'System32\spool\PRINTERS'
        $count = @(Get-ChildItem $dir -File -ErrorAction SilentlyContinue).Count
        Get-ChildItem $dir -File -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
        Start-Service -Name Spooler -ErrorAction Stop
        "Удалено файлов из очереди: $count. Spooler: $((Get-Service Spooler).Status)"
    }

    if ($PSCmdlet.ShouldProcess($ComputerName, 'Остановить Spooler, удалить ВСЕ задания печати, запустить Spooler')) {
        if ($ComputerName -in @('localhost', '.', '127.0.0.1', $env:COMPUTERNAME)) {
            & $fix
        }
        else {
            Invoke-Command -ComputerName $ComputerName -ScriptBlock $fix -ErrorAction Stop
        }
    }
}