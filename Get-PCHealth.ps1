<#
.SYNOPSIS
    Быстрая диагностика ПК для хелпдеска + перезапуск "текущей" службы.

.DESCRIPTION
    Подключение:   . .\Get-PCHealth.ps1     (точка + пробел = загрузить функции в текущую сессию)

    Примеры:
        Get-PCHealth
        Get-PCHealth -ComputerName PC01 -Services Spooler,wuauserv
        'PC01','PC02','NETAKOGO' | Get-PCHealth -ReportPath .\report.html -CsvPath .\report.csv
        Get-Content .\pcs.txt | Get-PCHealth | Where-Object Warnings | Format-Table

        Restart-ServiceIfLeaking -ServiceName VDRS -MaxMemoryMB 2000 -WhatIf
        Restart-ServiceIfLeaking -ComputerName SERVER01 -ServiceName VDRS -MaxMemoryMB 2000 -LogPath C:\Logs\vdrs.log

    Для удалённых машин нужен WinRM (Enable-PSRemoting на целевой машине, в домене обычно уже включено)
    и права администратора на ней. Локальная машина работает без WinRM.
#>

function Test-IsLocalComputer {
    param([string]$ComputerName)
    $ComputerName -in @('localhost', '.', '127.0.0.1', $env:COMPUTERNAME) -or
        $ComputerName -like "$env:COMPUTERNAME.*"
}

function Get-PCHealth {
    [CmdletBinding()]
    param (
        [Parameter(ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('Name', 'CN')]
        [string[]]$ComputerName = 'localhost',

        # Службы, статус которых нужно показать
        [string[]]$Services,

        # Пороги для предупреждений
        [int]$MaxUptimeDays   = 14,
        [int]$MinFreeDiskPct  = 10,
        [int]$MaxRamUsedPct   = 90,

        # Отчёты
        [string]$ReportPath,
        [string]$CsvPath
    )

    begin {
        # Копим результаты, чтобы в конце сделать отчёт
        $results = [System.Collections.Generic.List[object]]::new()
    }

    process {
        foreach ($computer in $ComputerName) {
            Write-Verbose "Проверяю $computer..."

            # ---------- 1. Пинг ----------
            # -ComputerName работает и в Windows PowerShell 5.1, и в PowerShell 7
            $online = Test-Connection -ComputerName $computer -Count 1 -Quiet -ErrorAction SilentlyContinue

            if (-not $online) {
                Write-Verbose "$computer не отвечает на пинг"
                $obj = [PSCustomObject]@{
                    ComputerName  = $computer
                    Online        = $false
                    LoggedOnUser  = $null
                    UptimeDays    = $null
                    LastBoot      = $null
                    FreeDiskC_GB  = $null
                    FreeDiskC_Pct = $null
                    RAMUsedPct    = $null
                    IPAddress     = $null
                    TopProcesses  = $null
                    Services      = $null
                    Warnings      = 'OFFLINE (нет ответа на пинг)'
                }
                $results.Add($obj)
                $obj
                continue
            }

            # ---------- 2. CIM-сессия ----------
            # Для локальной машины сессия не нужна (и не нужен WinRM)
            $cimParams = @{ ErrorAction = 'Stop' }
            $session   = $null

            try {
                if (-not (Test-IsLocalComputer $computer)) {
                    $session = New-CimSession -ComputerName $computer -ErrorAction Stop
                    $cimParams.CimSession = $session
                }

                # ---------- 3. Сбор данных ----------
                $os   = Get-CimInstance -ClassName Win32_OperatingSystem @cimParams
                $cs   = Get-CimInstance -ClassName Win32_ComputerSystem  @cimParams
                $disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='C:'" @cimParams

                $uptime = (Get-Date) - $os.LastBootUpTime

                $freeGB  = [math]::Round($disk.FreeSpace / 1GB, 1)
                $freePct = [math]::Round($disk.FreeSpace / $disk.Size * 100, 1)

                # Память в Win32_OperatingSystem в КИЛОБАЙТАХ, но для процента единицы не важны
                $ramUsedPct = [math]::Round(
                    ($os.TotalVisibleMemorySize - $os.FreePhysicalMemory) / $os.TotalVisibleMemorySize * 100, 1)

                # IPv4-адреса активных адаптеров
                $ip = Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter 'IPEnabled=True' @cimParams |
                    ForEach-Object { $_.IPAddress } |
                    Where-Object { $_ -match '^\d{1,3}(\.\d{1,3}){3}$' -and $_ -notlike '169.254.*' }

                # Топ-5 процессов по памяти (через CIM, поэтому работает и удалённо)
                $top = Get-CimInstance -ClassName Win32_Process @cimParams |
                    Sort-Object WorkingSetSize -Descending |
                    Select-Object -First 5 |
                    ForEach-Object { '{0} ({1} MB)' -f $_.Name, [math]::Round($_.WorkingSetSize / 1MB) }

                # Статус служб
                $svcText = $null
                $badServices = @()
                if ($Services) {
                    $filter = ($Services | ForEach-Object { "Name='$_'" }) -join ' OR '
                    $svc = Get-CimInstance -ClassName Win32_Service -Filter $filter @cimParams
                    $svcText = ($svc | ForEach-Object { '{0}: {1}' -f $_.Name, $_.State }) -join '; '

                    $badServices = $svc | Where-Object { $_.State -ne 'Running' } | ForEach-Object { $_.Name }
                    # Службы, которых вообще нет на машине
                    $missing = $Services | Where-Object { $_ -notin $svc.Name }
                    if ($missing) { $badServices += $missing | ForEach-Object { "$_ (не найдена)" } }
                }

                # ---------- 4. Предупреждения ----------
                $warnings = @()
                if ($uptime.Days -gt $MaxUptimeDays) { $warnings += "Без перезагрузки $($uptime.Days) дн." }
                if ($freePct -lt $MinFreeDiskPct)     { $warnings += "Мало места на C: ($freePct%)" }
                if ($ramUsedPct -gt $MaxRamUsedPct)   { $warnings += "RAM занята на $ramUsedPct%" }
                if ($badServices)                     { $warnings += "Службы не работают: $($badServices -join ', ')" }

                # ---------- 5. Результат ----------
                $obj = [PSCustomObject]@{
                    ComputerName  = $computer
                    Online        = $true
                    LoggedOnUser  = $cs.UserName
                    UptimeDays    = $uptime.Days
                    LastBoot      = $os.LastBootUpTime
                    FreeDiskC_GB  = $freeGB
                    FreeDiskC_Pct = $freePct
                    RAMUsedPct    = $ramUsedPct
                    IPAddress     = $ip -join ', '
                    TopProcesses  = $top -join '; '
                    Services      = $svcText
                    Warnings      = $warnings -join '; '
                }
            }
            catch {
                # Пингуется, но CIM/WinRM недоступен (фаервол, нет прав, WinRM выключен)
                Write-Verbose "Ошибка на ${computer}: $($_.Exception.Message)"
                $obj = [PSCustomObject]@{
                    ComputerName  = $computer
                    Online        = $true
                    LoggedOnUser  = $null
                    UptimeDays    = $null
                    LastBoot      = $null
                    FreeDiskC_GB  = $null
                    FreeDiskC_Pct = $null
                    RAMUsedPct    = $null
                    IPAddress     = $null
                    TopProcesses  = $null
                    Services      = $null
                    Warnings      = "Пингуется, но нет доступа к CIM/WinRM: $($_.Exception.Message)"
                }
            }
            finally {
                if ($session) { Remove-CimSession $session }
            }

            $results.Add($obj)
            $obj
        }
    }

    end {
        if ($CsvPath) {
            $results | Export-Csv -Path $CsvPath -NoTypeInformation -Encoding UTF8 -Delimiter ';'
            Write-Verbose "CSV сохранён: $CsvPath"
        }

        if ($ReportPath) {
            $enc = { param($s) [System.Net.WebUtility]::HtmlEncode([string]$s) }
            $columns = 'ComputerName', 'Online', 'LoggedOnUser', 'UptimeDays', 'FreeDiskC_GB',
                       'FreeDiskC_Pct', 'RAMUsedPct', 'IPAddress', 'TopProcesses', 'Services', 'Warnings'

            $header = ($columns | ForEach-Object { "<th>$_</th>" }) -join ''
            $rows = foreach ($r in $results) {
                $class = if (-not $r.Online) { 'offline' } elseif ($r.Warnings) { 'warn' } else { 'ok' }
                $cells = ($columns | ForEach-Object { "<td>$(& $enc $r.$_)</td>" }) -join ''
                "<tr class='$class'>$cells</tr>"
            }

            $html = @"
<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>PC Health Report</title>
<style>
  body  { font-family: Segoe UI, Arial, sans-serif; font-size: 13px; margin: 20px; }
  h1    { font-size: 18px; }
  table { border-collapse: collapse; width: 100%; }
  th, td { border: 1px solid #ccc; padding: 6px 8px; text-align: left; vertical-align: top; }
  th    { background: #2f3b52; color: #fff; }
  tr.ok      { background: #eef9ee; }
  tr.warn    { background: #fff4d6; }
  tr.offline { background: #fbe3e3; color: #8a1f1f; }
</style></head>
<body>
<h1>PC Health Report &mdash; $(Get-Date -Format 'yyyy-MM-dd HH:mm') ($env:USERNAME)</h1>
<table><tr>$header</tr>
$($rows -join "`n")
</table></body></html>
"@
            $html | Out-File -FilePath $ReportPath -Encoding utf8
            Write-Verbose "HTML-отчёт сохранён: $ReportPath"
        }
    }
}


function Restart-ServiceIfLeaking {
    <#
    .SYNOPSIS
        Перезапускает службу, если её процесс съел больше MaxMemoryMB. Пишет лог.
        Всегда сначала пробуй с -WhatIf.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param (
        [string]$ComputerName = 'localhost',

        [Parameter(Mandatory)]
        [string]$ServiceName,

        [Parameter(Mandatory)]
        [int]$MaxMemoryMB,

        [string]$LogPath = "$env:TEMP\Restart-ServiceIfLeaking.log"
    )

    $isLocal   = Test-IsLocalComputer $ComputerName
    $cimParams = @{ ErrorAction = 'Stop' }
    if (-not $isLocal) { $cimParams.ComputerName = $ComputerName }

    function Write-Log([string]$Message) {
        $line = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $ComputerName, $Message
        Write-Verbose $line
        # Лог пишем и в режиме -WhatIf, иначе в нём не будет видно проверок
        Add-Content -Path $LogPath -Value $line -WhatIf:$false
    }

    try {
        $svc = Get-CimInstance -ClassName Win32_Service -Filter "Name='$ServiceName'" @cimParams
    }
    catch {
        Write-Log "ОШИБКА: не удалось получить службу: $($_.Exception.Message)"
        throw
    }

    if (-not $svc) {
        Write-Log "Служба '$ServiceName' не найдена. Проверь имя: Get-Service *$ServiceName*"
        return
    }
    if ($svc.State -ne 'Running' -or $svc.ProcessId -eq 0) {
        Write-Log "Служба '$ServiceName' не запущена (State=$($svc.State))"
        return
    }

    $proc  = Get-CimInstance -ClassName Win32_Process -Filter "ProcessId=$($svc.ProcessId)" @cimParams
    $memMB = [math]::Round($proc.WorkingSetSize / 1MB)

    $result = [PSCustomObject]@{
        ComputerName = $ComputerName
        Service      = $ServiceName
        Process      = $proc.Name
        MemoryMB     = $memMB
        ThresholdMB  = $MaxMemoryMB
        Restarted    = $false
    }

    if ($memMB -le $MaxMemoryMB) {
        Write-Log "OK: $ServiceName ($($proc.Name)) = $memMB MB (порог $MaxMemoryMB MB)"
        return $result
    }

    Write-Log "ПРЕВЫШЕНИЕ: $ServiceName ($($proc.Name)) = $memMB MB > $MaxMemoryMB MB"

    if ($PSCmdlet.ShouldProcess("$ServiceName на $ComputerName ($memMB MB)", 'Перезапуск службы')) {
        try {
            if ($isLocal) {
                Restart-Service -Name $ServiceName -Force -ErrorAction Stop
            }
            else {
                Invoke-Command -ComputerName $ComputerName -ErrorAction Stop -ScriptBlock {
                    param($name) Restart-Service -Name $name -Force -ErrorAction Stop
                } -ArgumentList $ServiceName
            }
            Write-Log "Служба $ServiceName перезапущена"
            $result.Restarted = $true
        }
        catch {
            Write-Log "ОШИБКА перезапуска: $($_.Exception.Message)"
            throw
        }
    }

    $result
}