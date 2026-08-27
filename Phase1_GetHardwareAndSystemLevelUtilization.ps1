<#
.SYNOPSIS
    Comprehensive 3-Phase SQL Server Load Assessment with Dynamic Instance Discovery.
.DESCRIPTION
    Dynamically scans target computer names for all running SQL Server instances,
    gathers Host OS metrics, Engine/Wait statistics, and Database File I/O latencies,
    and outputs a consolidated HTML dashboard with Green/Yellow/Red indicators.
.EXAMPLE
    .\Assess-SqlServerFullReport.ps1 -ComputerNames "SQLHOST01", "SQLHOST02" -OutputPath "C:\Reports\SqlAssessment.html"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string[]]$ComputerNames=$env:COMPUTERNAME,

    [Parameter(Mandatory = $false)]
    [string]$OutputPath = "\SQL_Server_Assessment_Report.html"
)

function Get-SqlInstancesDynamic {
    param([string]$ComputerName)
    
    $instances = @()
    try {
        # Discover all running SQL Server database engine services
        $sqlServices = Get-CimInstance -ComputerName $ComputerName -ClassName Win32_Service `
            -Filter "Name LIKE 'MSSQL%' AND State='Running'" -ErrorAction Stop |
            Where-Object { $_.Name -match '^MSSQLSERVER$' -or $_.Name -match '^MSSQL\$(.+)$' }

        foreach ($svc in $sqlServices) {
            if ($svc.Name -eq 'MSSQLSERVER') {
                $instances += "$ComputerName" # Default instance
            }
            elseif ($svc.Name -match '^MSSQL\$(.+)$') {
                $instanceName = $Matches[1]
                $instances += "$ComputerName\$instanceName" # Named instance
            }
        }
    }
    catch {
        Write-Warning "Could not dynamically discover SQL services on [$ComputerName]: $($_.Exception.Message)"
    }
    return $instances
}

function Get-StatusBadge {
    param(
        [string]$Level,
        [string]$Text
    )
    $bg = switch ($Level) {
        'GREEN'  { '#28a745' }
        'YELLOW' { '#ffc107; color: #212529 !important;' }
        'RED'    { '#dc3545' }
        default  { '#6c757d' }
    }
    return "<span style='background-color:$bg; color:white; padding:3px 8px; border-radius:4px; font-weight:bold; font-size:11px;'>$Text</span>"
}

function Invoke-SqlQuery {
    param(
        [string]$ServerInstance,
        [string]$Query
    )
    $connString = "Server=$ServerInstance;Database=master;Integrated Security=True;TrustServerCertificate=True;Connect Timeout=15;"
    $conn = New-Object System.Data.SqlClient.SqlConnection($connString)
    try {
        $conn.Open()
        $cmd = $conn.CreateCommand()
        $cmd.CommandText = $Query
        $adapter = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
        $dataset = New-Object System.Data.DataSet
        [void]$adapter.Fill($dataset)
        return $dataset.Tables[0]
    }
    catch {
        Write-Warning "Failed to query SQL instance [$ServerInstance]: $($_.Exception.Message)"
        return $null
    }
    finally {
        if ($conn.State -eq 'Open') { $conn.Close() }
    }
}

$reportHtml = @"
<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8">
    <title>SQL Server Dynamic Load Assessment</title>
    <style>
        body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; margin: 30px; background-color: #f8f9fa; color: #333; }
        h1 { color: #1a252f; border-bottom: 2px solid #007bff; padding-bottom: 8px; }
        h2 { color: #2c3e50; margin-top: 35px; border-left: 5px solid #007bff; padding-left: 10px; }
        h3 { color: #495057; margin-top: 20px; }
        .card { background: white; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); padding: 20px; margin-bottom: 25px; }
        table { border-collapse: collapse; width: 100%; margin: 12px 0 20px 0; font-size: 13px; }
        th { background-color: #343a40; color: white; text-align: left; padding: 10px 12px; }
        td { border: 1px solid #dee2e6; padding: 8px 12px; }
        tr:nth-child(even) { background-color: #fdfdfd; }
        tr:hover { background-color: #f1f3f5; }
        .meta-text { font-size: 12px; color: #6c757d; margin-bottom: 10px; }
    </style>
</head>
<body>
    <h1>SQL Server Dynamic Load Assessment</h1>
    <div class="meta-text">Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | Target Hosts: $($ComputerNames -join ', ')</div>
"@

foreach ($hostName in $ComputerNames) {
    Write-Host "Connecting to Host: $hostName ..." -ForegroundColor Cyan

    $reportHtml += @"
    <div class="card">
        <h2>Host Server: $hostName</h2>
"@

    # ==========================================
    # PHASE 1: HOST & OS PERFORMANCE (CIM)
    # ==========================================
    Write-Host "  -> Collecting Phase 1 (Host & OS metrics)..." -ForegroundColor Gray
    $osPhaseRows = ""
    try {
        $cpuCim = Get-CimInstance -ComputerName $hostName -ClassName Win32_PerfFormattedData_PerfOS_Processor -Filter "Name='_Total'" -ErrorAction Stop
        $cpuPct = [math]::Round($cpuCim.PercentProcessorTime, 1)
        $cpuStatus = if ($cpuPct -gt 85) { 'RED' } elseif ($cpuPct -gt 70) { 'YELLOW' } else { 'GREEN' }

        $procSys = Get-CimInstance -ComputerName $hostName -ClassName Win32_PerfFormattedData_PerfOS_System -ErrorAction Stop
        $queueLen = $procSys.ProcessorQueueLength
        $cores = (Get-CimInstance -ComputerName $hostName -ClassName Win32_Processor | Measure-Object -Property NumberOfLogicalProcessors -Sum).Sum
        $queueThreshold = $cores * 2
        $queueStatus = if ($queueLen -gt $queueThreshold) { 'RED' } elseif ($queueLen -gt $cores) { 'YELLOW' } else { 'GREEN' }

        $osMem = Get-CimInstance -ComputerName $hostName -ClassName Win32_OperatingSystem -ErrorAction Stop
        $freeMemPct = [math]::Round(($osMem.FreePhysicalMemory / $osMem.TotalVisibleMemorySize) * 100, 1)
        $freeMemStatus = if ($freeMemPct -lt 5) { 'RED' } elseif ($freeMemPct -lt 10) { 'YELLOW' } else { 'GREEN' }

        $osPhaseRows += "<tr><td>% Processor Time (_Total)</td><td>$cpuPct %</td><td>&lt; 70%</td><td>$(Get-StatusBadge -Level $cpuStatus -Text "$cpuStatus ($cpuPct%)")</td></tr>"
        $osPhaseRows += "<tr><td>Processor Queue Length</td><td>$queueLen (Cores: $cores)</td><td>&lt; $queueThreshold (2x Cores)</td><td>$(Get-StatusBadge -Level $queueStatus -Text "$queueStatus ($queueLen)")</td></tr>"
        $osPhaseRows += "<tr><td>Available OS RAM %</td><td>$freeMemPct %</td><td>&gt; 10% Free</td><td>$(Get-StatusBadge -Level $freeMemStatus -Text "$freeMemStatus ($freeMemPct%)")</td></tr>"
    }
    catch {
        $osPhaseRows += "<tr><td colspan='4' style='color:red;'>Failed to collect Host CIM/WMI metrics: $($_.Exception.Message)</td></tr>"
    }

    $reportHtml += @"
        <h3>Phase 1: Host & OS Level Saturation</h3>
        <table>
            <tr><th>Metric</th><th>Observed Value</th><th>Threshold Guideline</th><th>Health Evaluation</th></tr>
            $osPhaseRows
        </table>
"@

    # ==========================================
    # DYNAMIC INSTANCE DISCOVERY
    # ==========================================
    Write-Host "  -> Discovering active SQL instances on $hostName..." -ForegroundColor Gray
    $detectedInstances = Get-SqlInstancesDynamic -ComputerName $hostName

    if ($detectedInstances.Count -eq 0) {
        $reportHtml += "<p style='color:#dc3545;'><strong>No running SQL Server engine instances were detected on this host.</strong></p>"
    }

    foreach ($instance in $detectedInstances) {
        Write-Host "     -> Processing Instance: $instance" -ForegroundColor Yellow

        # ==========================================
        # PHASE 2: SQL ENGINE, PLE & WAIT STATS
        # ==========================================
        $perfQuery = @"
        SELECT 
            (SELECT cntr_value FROM sys.dm_os_performance_counters WHERE counter_name = 'Page life expectancy' AND object_name LIKE '%Buffer Manager%') AS [PLE],
            (SELECT cntr_value FROM sys.dm_os_performance_counters WHERE counter_name = 'Batch Requests/sec' AND object_name LIKE '%SQL Statistics%') AS [BatchRequests],
            (SELECT cntr_value FROM sys.dm_os_performance_counters WHERE counter_name = 'SQL Compilations/sec' AND object_name LIKE '%SQL Statistics%') AS [Compilations],
            (SELECT CAST(committed_kb/1024.0/1024.0 AS DECIMAL(10,2)) FROM sys.dm_os_sys_info) AS [CommittedRAM_GB],
            (SELECT DATEDIFF(HOUR, sqlserver_start_time, GETDATE()) FROM sys.dm_os_sys_info) AS [UptimeHours];
"@
        $perfData = Invoke-SqlQuery -ServerInstance $instance -Query $perfQuery
        $engineRows = ""

        if ($perfData) {
            $ple = [int]$perfData.PLE[0]
            $comRAM = [decimal]$perfData.CommittedRAM_GB[0]
            $uptime = [int]$perfData.UptimeHours[0]
            
            $pleTarget = [math]::Max(300, [math]::Round(($comRAM / 4) * 300))
            $pleStatus = if ($ple -lt 300) { 'RED' } elseif ($ple -lt $pleTarget) { 'YELLOW' } else { 'GREEN' }

            $engineRows += "<tr><td>SQL Service Uptime</td><td>$uptime Hours</td><td>N/A</td><td>$(Get-StatusBadge -Level 'INFO' -Text "UPTIME: $uptime hrs")</td></tr>"
            $engineRows += "<tr><td>Page Life Expectancy (PLE)</td><td>$ple seconds</td><td>&gt; $pleTarget s (based on RAM)</td><td>$(Get-StatusBadge -Level $pleStatus -Text "$pleStatus ($ple s)")</td></tr>"
            $engineRows += "<tr><td>Instance Committed RAM</td><td>$comRAM GB</td><td>Config Max Server Mem</td><td>$(Get-StatusBadge -Level 'INFO' -Text "$comRAM GB")</td></tr>"
        }

        # Query Top Waits & Signal Wait %
        $waitQuery = @"
        WITH [Waits] AS (
            SELECT wait_type, wait_time_ms, signal_wait_time_ms, waiting_tasks_count,
                   100.0 * wait_time_ms / NULLIF(SUM(wait_time_ms) OVER(), 0) AS [Percentage],
                   ROW_NUMBER() OVER(ORDER BY wait_time_ms DESC) AS [RowNum]
            FROM sys.dm_os_wait_stats
            WHERE wait_type NOT IN (
                'BROKER_EVENTHANDLER','BROKER_RECEIVE_WAITFOR','BROKER_TASK_STOP','BROKER_TO_FLUSH','BROKER_TRANSMITTER',
                'CHECKPOINT_QUEUE','CHKPT','CLR_AUTO_EVENT','CLR_MANUAL_EVENT','CXCONSUMER','DIRTY_PAGE_POLL',
                'DISPATCHER_QUEUE_SEMAPHORE','FT_IFTS_SCHEDULER_IDLE_WAIT','HADR_FILESTREAM_IOMGR_IOCOMPLETION',
                'LAZYWRITER_SLEEP','LOGMGR_QUEUE','MEMORY_ALLOCATION_EXT','ONDEMAND_TASK_QUEUE','PREEMPTIVE_OS_FILEOPS',
                'QDS_ASYNC_QUEUE','QDS_CLEANUP_STALE_QUERIES_TASK_MAIN_LOOP_SLEEP','QDS_SHUTDOWN_QUEUE','REDO_THREAD_PENDING_WORK',
                'REQUEST_FOR_DEADLOCK_SEARCH','RESOURCE_QUEUE','SERVER_IDLE_CHECK','SLEEP_TASK','SLEEP_SYSTEMTASK',
                'SQLTRACE_BUFFER_FLUSH','SQLTRACE_INCREMENTAL_FLUSH_SLEEP','UCS_SESSION_REGISTRATION','WAITFOR','XE_TIMER_EVENT','XE_DISPATCHER_WAIT'
            ) AND waiting_tasks_count > 0
        )
        SELECT TOP 5
            wait_type,
            CAST(wait_time_ms / 1000.0 AS DECIMAL(16,2)) AS Wait_S,
            CAST(signal_wait_time_ms / 1000.0 AS DECIMAL(16,2)) AS Signal_S,
            CAST((signal_wait_time_ms * 100.0) / NULLIF(wait_time_ms,0) AS DECIMAL(5,2)) AS SignalPct,
            CAST(Percentage AS DECIMAL(5,2)) AS PctOfTotal
        FROM Waits
        ORDER BY wait_time_ms DESC;
"@
        $waitData = Invoke-SqlQuery -ServerInstance $instance -Query $waitQuery
        $waitRows = ""
        if ($waitData) {
            foreach ($row in $waitData) {
                $sigPct = [decimal]$row.SignalPct
                $sigStatus = if ($sigPct -gt 25) { 'RED' } elseif ($sigPct -gt 15) { 'YELLOW' } else { 'GREEN' }
                $waitRows += "<tr>
                    <td><strong>$($row.wait_type)</strong></td>
                    <td>$($row.Wait_S) s</td>
                    <td>$($row.Signal_S) s</td>
                    <td>$($row.SignalPct) %</td>
                    <td>$($row.PctOfTotal) %</td>
                    <td>$(Get-StatusBadge -Level $sigStatus -Text "$sigStatus (Signal $sigPct%)")</td>
                </tr>"
            }
        }

        # ==========================================
        # PHASE 3: PER-DATABASE & FILE I/O LATENCIES
        # ==========================================
        $ioQuery = @"
        SELECT TOP 10
            DB_NAME(vfs.database_id) AS DatabaseName,
            mf.name AS LogicalName,
            mf.type_desc AS FileType,
            CASE WHEN vfs.num_of_reads = 0 THEN 0 ELSE (vfs.io_stall_read_ms / vfs.num_of_reads) END AS AvgReadLatency_ms,
            CASE WHEN vfs.num_of_writes = 0 THEN 0 ELSE (vfs.io_stall_write_ms / vfs.num_of_writes) END AS AvgWriteLatency_ms,
            CAST((vfs.num_of_bytes_read + vfs.num_of_bytes_written)/1024.0/1024.0 AS DECIMAL(14,2)) AS TotalMB
        FROM sys.dm_io_virtual_file_stats(NULL, NULL) AS vfs
        JOIN sys.master_files AS mf ON vfs.database_id = mf.database_id AND vfs.file_id = mf.file_id
        ORDER BY (vfs.io_stall_read_ms + vfs.io_stall_write_ms) DESC;
"@
        $ioData = Invoke-SqlQuery -ServerInstance $instance -Query $ioQuery
        $ioRows = ""
        if ($ioData) {
            foreach ($io in $ioData) {
                $rLat = [int]$io.AvgReadLatency_ms
                $wLat = [int]$io.AvgWriteLatency_ms

                $rStatus = if ($rLat -gt 20) { 'RED' } elseif ($rLat -gt 15) { 'YELLOW' } else { 'GREEN' }
                $wStatus = if ($wLat -gt 15) { 'RED' } elseif ($wLat -gt 5)  { 'YELLOW' } else { 'GREEN' }
                
                $overallIoStatus = if ($rStatus -eq 'RED' -or $wStatus -eq 'RED') { 'RED' } elseif ($rStatus -eq 'YELLOW' -or $wStatus -eq 'YELLOW') { 'YELLOW' } else { 'GREEN' }

                $ioRows += "<tr>
                    <td><strong>$($io.DatabaseName)</strong></td>
                    <td>$($io.LogicalName)</td>
                    <td>$($io.FileType)</td>
                    <td>$rLat ms $(Get-StatusBadge -Level $rStatus -Text "$rLat ms")</td>
                    <td>$wLat ms $(Get-StatusBadge -Level $wStatus -Text "$wLat ms")</td>
                    <td>$($io.TotalMB) MB</td>
                    <td>$(Get-StatusBadge -Level $overallIoStatus -Text $overallIoStatus)</td>
                </tr>"
            }
        }

        $reportHtml += @"
        <div style="margin-left: 15px; border-left: 3px solid #17a2b8; padding-left: 15px; margin-top: 20px;">
            <h3>Instance: $instance</h3>
            <h4>Phase 2: SQL Engine Health & Top Wait Statistics</h4>
            <table>
                <tr><th>Metric</th><th>Observed Value</th><th>Target Guideline</th><th>Evaluation</th></tr>
                $engineRows
            </table>
            <table>
                <tr><th>Wait Type</th><th>Total Wait Time (s)</th><th>Signal Wait (s)</th><th>Signal CPU %</th><th>% of Total Waits</th><th>CPU Pressure Status</th></tr>
                $waitRows
            </table>

            <h4>Phase 3: Top Database Files by I/O Latency</h4>
            <table>
                <tr><th>Database Name</th><th>Logical File</th><th>FileType</th><th>Read Latency</th><th>Write Latency</th><th>Total Throughput</th><th>I/O Health</th></tr>
                $ioRows
            </table>
        </div>
"@
    }

    $reportHtml += @"
    </div>
"@
}

$reportHtml += @"
</body>
</html>
"@

$reportHtml | Out-File -FilePath $OutputPath -Encoding utf8
Write-Host "Report successfully generated at: $OutputPath" -ForegroundColor Green