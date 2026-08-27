<#
.SYNOPSIS
    Captures real-time SQL Server Engine Throughput and active Wait Statistics across automatically discovered instances.
.DESCRIPTION
    Discovers instances on the local/remote network using:
      1. Direct probe + Remote Registry on target hosts.
      2. SQL Server Browser UDP Broadcast / SSRP (SqlDataSourceEnumerator via .NET).
      3. Local machine registry fallback.
    Takes two DMV/Counter snapshots over a defined sample interval ($SampleSeconds),
    calculates real-time rates (Batch Requests/s, Compilations/s, Page Reads/s, PLE),
    and aggregates non-idle delta waits with Green/Yellow/Red evaluation badges.
    Saves the HTML report directly in the same directory as the script.
.EXAMPLE
    .\Assess-SqlPhase2Throughput-AutoDiscover.ps1 -TargetHosts "sccm2" -SampleSeconds 15
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false, Position = 0)]
    [string[]]$TargetHosts,

    [Parameter(Mandatory = $false)]
    [int]$SampleSeconds = 15,

    [Parameter(Mandatory = $false)]
    [string]$OutputPath = (Join-Path -Path $PSScriptRoot -ChildPath "SQL_Phase2_Throughput_Report.html")
)

if (-not $OutputPath -or $OutputPath -eq "SQL_Phase2_Throughput_Report.html") {
    $scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $OutputPath = Join-Path -Path $scriptDir -ChildPath "SQL_Phase2_Throughput_Report.html"
}

function Discover-SqlInstances {
    param([string[]]$Hosts)
    
    $discovered = [System.Collections.Generic.List[string]]::new()

    # Method 1: Probe default port + remote registry for provided hosts
    if ($Hosts -and $Hosts.Count -gt 0) {
        foreach ($h in $Hosts) {
            Write-Host "Scanning host [$h] for SQL Server instances..." -ForegroundColor Gray
            
            $connStringDefault = "Server=$h;Database=master;Integrated Security=True;TrustServerCertificate=True;Connect Timeout=3;"
            $testConn = New-Object System.Data.SqlClient.SqlConnection($connStringDefault)
            try {
                $testConn.Open()
                $discovered.Add($h)
                $testConn.Close()
            } catch { }

            try {
                $reg = [Microsoft.Win32.RegistryKey]::OpenRemoteBaseKey('LocalMachine', $h)
                $subKey = $reg.OpenSubKey('SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL')
                if ($subKey) {
                    foreach ($instName in $subKey.GetValueNames()) {
                        $fullInst = if ($instName -eq 'MSSQLSERVER') { "$h" } else { "$h\$instName" }
                        if (-not $discovered.Contains($fullInst)) { $discovered.Add($fullInst) }
                    }
                }
            } catch { }
        }
    }

    # Method 2: Use SqlDataSourceEnumerator (.NET SQL Browser enumeration across the network/domain)
    Write-Host "Broadcasting SQL Browser Enumerator (SSRP UDP 1434)..." -ForegroundColor Gray
    try {
        $factory = [System.Data.Sql.SqlDataSourceEnumerator]::Instance
        $table = $factory.GetDataSources()
        foreach ($row in $table.Rows) {
            $srv = $row['ServerName']
            $inst = $row['InstanceName']
            $full = if ([string]::IsNullOrWhiteSpace($inst)) { "$srv" } else { "$srv\$inst" }
            
            if ($Hosts -and $Hosts.Count -gt 0) {
                if ($Hosts -contains $srv -and -not $discovered.Contains($full)) {
                    $discovered.Add($full)
                }
            } else {
                if (-not $discovered.Contains($full)) {
                    $discovered.Add($full)
                }
            }
        }
    } catch {
        Write-Warning "SQL Browser discovery encountered an issue: $($_.Exception.Message)"
    }

    # Method 3: Local computer inspection fallback
    if ($discovered.Count -eq 0 -and (-not $Hosts -or $Hosts.Count -eq 0)) {
        try {
            $localInstances = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL' -ErrorAction SilentlyContinue
            if ($localInstances) {
                foreach ($prop in $localInstances.PSObject.Properties) {
                    if ($prop.Name -notmatch '^PS.*') {
                        $name = $prop.Name
                        $entry = if ($name -eq 'MSSQLSERVER') { $env:COMPUTERNAME } else { "$($env:COMPUTERNAME)\$name" }
                        $discovered.Add($entry)
                    }
                }
            }
        } catch { }
    }

    return $discovered | Sort-Object -Unique
}

function Get-StatusBadge {
    param([string]$Level, [string]$Text)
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
        $cmd.CommandTimeout = 90
        $adapter = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
        $dataset = New-Object System.Data.DataSet
        [void]$adapter.Fill($dataset)
        return $dataset
    }
    catch {
        Write-Warning "Could not query [$ServerInstance]: $($_.Exception.Message)"
        return $null
    }
    finally {
        if ($conn.State -eq 'Open') { $conn.Close() }
    }
}

Write-Host "Auto-discovering SQL Server instances..." -ForegroundColor Cyan
$SqlInstances = Discover-SqlInstances -Hosts $TargetHosts

if (-not $SqlInstances -or $SqlInstances.Count -eq 0) {
    Write-Error "No SQL Server instances were automatically discovered. Ensure SQL Server Browser is running or specify host names."
    return
}

Write-Host "Discovered $($SqlInstances.Count) instance(s): $($SqlInstances -join ', ')" -ForegroundColor Green

$reportHtml = @"
<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8">
    <title>SQL Server Phase 2: Engine Throughput & Wait Analysis</title>
    <style>
        body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; margin: 30px; background-color: #f8f9fa; color: #333; }
        h1 { color: #1a252f; border-bottom: 2px solid #007bff; padding-bottom: 8px; }
        h2 { color: #2c3e50; margin-top: 30px; border-left: 5px solid #007bff; padding-left: 10px; }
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
    <h1>SQL Server Phase 2: Engine Throughput & Wait Analysis</h1>
    <div class="meta-text">Sample Interval: $SampleSeconds seconds | Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | Discovered Instances: $($SqlInstances -join ', ')</div>
"@

foreach ($instance in $SqlInstances) {
    Write-Host "Sampling Phase 2 metrics on [$instance] over $SampleSeconds seconds..." -ForegroundColor Yellow

    $sqlDeltaScript = @"
SET NOCOUNT ON;

IF OBJECT_ID('tempdb..#P0') IS NOT NULL DROP TABLE #P0;
IF OBJECT_ID('tempdb..#P1') IS NOT NULL DROP TABLE #P1;
IF OBJECT_ID('tempdb..#W0') IS NOT NULL DROP TABLE #W0;
IF OBJECT_ID('tempdb..#W1') IS NOT NULL DROP TABLE #W1;

SELECT RTRIM(counter_name) AS counter_name, cntr_value, GETDATE() AS cap_time
INTO #P0
FROM sys.dm_os_performance_counters
WHERE (object_name LIKE '%SQL Statistics%' AND counter_name IN ('Batch Requests/sec', 'SQL Compilations/sec', 'SQL Re-Compilations/sec'))
   OR (object_name LIKE '%Buffer Manager%' AND counter_name IN ('Page life expectancy', 'Page lookups/sec', 'Page reads/sec', 'Page writes/sec'))
   OR (object_name LIKE '%Transactions%' AND counter_name = 'Transactions/sec');

SELECT RTRIM(wait_type) AS wait_type, waiting_tasks_count, wait_time_ms, signal_wait_time_ms
INTO #W0
FROM sys.dm_os_wait_stats;

WAITFOR DELAY '00:00:$($SampleSeconds.ToString("00"))';

SELECT RTRIM(counter_name) AS counter_name, cntr_value, GETDATE() AS cap_time
INTO #P1
FROM sys.dm_os_performance_counters
WHERE (object_name LIKE '%SQL Statistics%' AND counter_name IN ('Batch Requests/sec', 'SQL Compilations/sec', 'SQL Re-Compilations/sec'))
   OR (object_name LIKE '%Buffer Manager%' AND counter_name IN ('Page life expectancy', 'Page lookups/sec', 'Page reads/sec', 'Page writes/sec'))
   OR (object_name LIKE '%Transactions%' AND counter_name = 'Transactions/sec');

SELECT RTRIM(wait_type) AS wait_type, waiting_tasks_count, wait_time_ms, signal_wait_time_ms
INTO #W1
FROM sys.dm_os_wait_stats;

DECLARE @DurationSec DECIMAL(10,2) = DATEDIFF(SECOND, (SELECT MIN(cap_time) FROM #P0), (SELECT MIN(cap_time) FROM #P1));

-- Result Set 0: Perf Counters
SELECT 
    p1.counter_name AS [Metric],
    CASE 
        WHEN p1.counter_name = 'Page life expectancy' THEN CAST(p1.cntr_value AS DECIMAL(14,2))
        ELSE CAST((p1.cntr_value - p0.cntr_value) / NULLIF(@DurationSec, 0) AS DECIMAL(14, 2))
    END AS [RateValue],
    (SELECT p1_br.cntr_value - p0_br.cntr_value FROM #P1 p1_br JOIN #P0 p0_br ON p1_br.counter_name = p0_br.counter_name WHERE p1_br.counter_name = 'Batch Requests/sec') AS [DeltaBatchRequests]
FROM #P1 p1
JOIN #P0 p0 ON p1.counter_name = p0.counter_name;

-- Result Set 1: Active Waits
WITH [DeltaWaits] AS (
    SELECT 
        w1.wait_type,
        (w1.waiting_tasks_count - w0.waiting_tasks_count) AS [DeltaWaitCount],
        (w1.wait_time_ms - w0.wait_time_ms) / 1000.0 AS [DeltaWaitSec],
        (w1.signal_wait_time_ms - w0.signal_wait_time_ms) / 1000.0 AS [DeltaSignalWaitSec]
    FROM #W1 w1
    JOIN #W0 w0 ON w1.wait_type = w0.wait_type
    WHERE (w1.wait_time_ms - w0.wait_time_ms) > 0
      AND w1.wait_type NOT IN (
          'BROKER_EVENTHANDLER','BROKER_RECEIVE_WAITFOR','BROKER_TASK_STOP','BROKER_TO_FLUSH','BROKER_TRANSMITTER',
          'CHECKPOINT_QUEUE','CHKPT','CLR_AUTO_EVENT','CLR_MANUAL_EVENT','CXCONSUMER','DIRTY_PAGE_POLL',
          'DISPATCHER_QUEUE_SEMAPHORE','FT_IFTS_SCHEDULER_IDLE_WAIT','HADR_FILESTREAM_IOMGR_IOCOMPLETION',
          'LAZYWRITER_SLEEP','LOGMGR_QUEUE','MEMORY_ALLOCATION_EXT','ONDEMAND_TASK_QUEUE','PREEMPTIVE_OS_FILEOPS',
          'QDS_ASYNC_QUEUE','QDS_CLEANUP_STALE_QUERIES_TASK_MAIN_LOOP_SLEEP','QDS_PERSIST_TASK_MAIN_LOOP_SLEEP',
          'QDS_SHUTDOWN_QUEUE','REDO_THREAD_PENDING_WORK','REQUEST_FOR_DEADLOCK_SEARCH','RESOURCE_QUEUE',
          'SERVER_IDLE_CHECK','SLEEP_TASK','SLEEP_SYSTEMTASK','SQLTRACE_BUFFER_FLUSH','SQLTRACE_INCREMENTAL_FLUSH_SLEEP',
          'SP_SERVER_DIAGNOSTICS_SLEEP','SOS_WORK_DISPATCHER','UCS_SESSION_REGISTRATION','WAITFOR','XE_TIMER_EVENT','XE_DISPATCHER_WAIT'
      )
)
SELECT TOP 10
    wait_type,
    DeltaWaitSec,
    DeltaSignalWaitSec,
    DeltaWaitCount,
    CAST(CASE WHEN DeltaWaitSec = 0 THEN 0 ELSE (DeltaSignalWaitSec / DeltaWaitSec) * 100 END AS DECIMAL(5,2)) AS [Signal_CPU_Pct],
    CAST((DeltaWaitSec / NULLIF(SUM(DeltaWaitSec) OVER(), 0)) * 100.0 AS DECIMAL(5,2)) AS [PctOfIntervalWaits]
FROM [DeltaWaits]
ORDER BY DeltaWaitSec DESC;
"@

    $ds = Invoke-SqlQuery -ServerInstance $instance -Query $sqlDeltaScript
    $perfTableHtml = ""
    $waitTableHtml = ""

    if ($ds -and $ds.Tables.Count -ge 2) {
        $perfRows = $ds.Tables[0]
        $waitRows = $ds.Tables[1]

        $brRow = $perfRows | Where-Object { $_.Metric -eq 'Batch Requests/sec' }
        $compRow = $perfRows | Where-Object { $_.Metric -eq 'SQL Compilations/sec' }
        $brVal = if ($brRow) { [decimal]$brRow.RateValue } else { 0 }
        $compVal = if ($compRow) { [decimal]$compRow.RateValue } else { 0 }

        foreach ($p in $perfRows) {
            $metric = $p.Metric
            $val = [decimal]$p.RateValue
            $status = 'GREEN'
            $evalText = "Normal"
            $unit = "ops/sec"

            switch ($metric) {
                'Page life expectancy' {
                    $unit = "seconds"
                    if ($val -lt 300) { $status = 'RED'; $evalText = "Severe Memory Pressure (<300s)" }
                    elseif ($val -lt 600) { $status = 'YELLOW'; $evalText = "Moderate Cache Churn" }
                    else { $status = 'GREEN'; $evalText = "Healthy (>600s)" }
                }
                'SQL Compilations/sec' {
                    $compRatio = if ($brVal -gt 0) { ($compVal / $brVal) * 100 } else { 0 }
                    if ($compRatio -gt 25) { $status = 'YELLOW'; $evalText = "High Compilation Ratio ($([math]::Round($compRatio,1))% of Batch Requests)" }
                    else { $status = 'GREEN'; $evalText = "Normal Reuse" }
                }
                'Page reads/sec' {
                    if ($val -gt 200) { $status = 'YELLOW'; $evalText = "High Physical Disk Reads/sec" }
                }
            }

            $perfTableHtml += "<tr><td><strong>$metric</strong></td><td>$val $unit</td><td>$(Get-StatusBadge -Level $status -Text $evalText)</td></tr>"
        }

        if ($waitRows.Rows.Count -eq 0) {
            $waitTableHtml = "<tr><td colspan='6' style='color:#28a745; text-align:center;'><em>No non-idle wait bottlenecks recorded during this $SampleSeconds-second window.</em></td></tr>"
        }
        else {
            foreach ($w in $waitRows) {
                $wType = $w.wait_type
                $wSec = [decimal]$w.DeltaWaitSec
                $sigPct = [decimal]$w.Signal_CPU_Pct
                $pctTotal = [decimal]$w.PctOfIntervalWaits

                $wStatus = 'GREEN'
                $wNote = 'Normal'

                if ($wType -match '^PAGEIOLATCH_') { $wStatus = 'RED'; $wNote = 'Storage I/O Read Bottleneck' }
                elseif ($wType -eq 'WRITELOG') { $wStatus = 'RED'; $wNote = 'Transaction Log Disk Flush Stall' }
                elseif ($wType -eq 'SOS_SCHEDULER_YIELD' -or $sigPct -gt 25) { $wStatus = 'YELLOW'; $wNote = 'CPU Scheduler / Core Contention' }
                elseif ($wType -match '^LCK_') { $wStatus = 'YELLOW'; $wNote = 'Locking / Concurrency Blocking' }

                $waitTableHtml += "<tr><td><strong>$wType</strong></td><td>$wSec s</td><td>$($w.DeltaSignalWaitSec) s</td><td>$sigPct %</td><td>$pctTotal %</td><td>$(Get-StatusBadge -Level $wStatus -Text "$wStatus $wNote")</td></tr>"
            }
        }
    }
    else {
        $perfTableHtml = "<tr><td colspan='3' style='color:red;'>Failed to capture metrics. Verify SQL permissions.</td></tr>"
    }

    $reportHtml += @"
    <div class="card">
        <h2>Instance: $instance</h2>
        <h3>Live Engine Throughput Rates ($SampleSeconds-second delta)</h3>
        <table>
            <tr><th>Engine Metric</th><th>Observed Rate / Value</th><th>Evaluation</th></tr>
            $perfTableHtml
        </table>

        <h3>Active Bottlenecks & Wait States During Sample Interval</h3>
        <table>
            <tr><th>Active Wait Type</th><th>Total Wait Duration (s)</th><th>Signal Wait (s)</th><th>Signal CPU %</th><th>% of Sample Waits</th><th>Bottleneck Evaluation</th></tr>
            $waitTableHtml
        </table>
    </div>
"@
}

$reportHtml += @"
</body>
</html>
"@

$reportHtml | Out-File -FilePath $OutputPath -Encoding utf8
Write-Host "Phase 2 Report successfully generated at: $OutputPath" -ForegroundColor Green
