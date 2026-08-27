<#
.SYNOPSIS
    Phase 3: Database Workload & Attribution Assessment (Local & Remote Engine Support).
.DESCRIPTION
    Runs seamlessly directly on the local SQL Server host (connecting via localhost / ".")
    or across remote instances.
    Evaluates:
      - Per-Database I/O Stalls, Volume & Latencies (from sys.dm_io_virtual_file_stats)
      - Per-Database Disk Allocation (from sys.master_files)
      - Active User Sessions (from sys.dm_exec_sessions)
      - Top 10 Most Expensive Queries Across the Instance (CPU, Duration, Logical Reads)
    Generates an HTML report in the script directory.
.EXAMPLE
    .\Phase3-AssessAttribution.ps1
    .\Phase3-AssessAttribution.ps1 -SqlInstances ".", "localhost"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false, Position = 0)]
    [string[]]$SqlInstances,

    [Parameter(Mandatory = $false)]
    [string]$OutputPath = "D:\Sources\SQLServerAssessment\SQL_Phase3_Database_Attribution_Report.html"
)

if (-not $OutputPath -or $OutputPath -eq "SQL_Phase3_Database_Attribution_Report.html") {
    $scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    $OutputPath = Join-Path -Path $scriptDir -ChildPath "SQL_Phase3_Database_Attribution_Report.html"
}

function Get-LocalSqlInstances {
    $localInst = [System.Collections.Generic.List[string]]::new()
    
    # Check local registry
    try {
        $regKey = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL' -ErrorAction SilentlyContinue
        if ($regKey) {
            foreach ($prop in $regKey.PSObject.Properties) {
                if ($prop.Name -notmatch '^PS.*') {
                    $name = $prop.Name
                    $entry = if ($name -eq 'MSSQLSERVER') { "." } else { ".\$name" }
                    $localInst.Add($entry)
                }
            }
        }
    } catch { }

    # Fallback to default local instance "." if none detected via registry
    if ($localInst.Count -eq 0) {
        $localInst.Add(".")
    }

    return $localInst | Sort-Object -Unique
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
        $cmd.CommandTimeout = 30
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

# If no instances specified, detect local instances directly on the machine
if (-not $SqlInstances -or $SqlInstances.Count -eq 0) {
    Write-Host "Running locally on database server. Detecting local SQL Server instances..." -ForegroundColor Cyan
    $SqlInstances = Get-LocalSqlInstances
}

Write-Host "Targeting Instance(s): $($SqlInstances -join ', ')" -ForegroundColor Green

$reportHtml = @"
<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8">
    <title>SQL Server Phase 3: Database Workload Attribution</title>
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
        .code-box { font-family: Consolas, Monaco, monospace; font-size: 11px; background-color: #f1f3f5; padding: 6px 10px; border-radius: 4px; max-width: 650px; overflow-x: auto; white-space: pre-wrap; word-break: break-all; }
        .glossary-card { background: #ffffff; border: 1px solid #ced4da; border-radius: 8px; padding: 20px; margin-top: 35px; }
        .glossary-item { margin-bottom: 15px; border-bottom: 1px solid #e9ecef; padding-bottom: 10px; }
        .glossary-title { font-weight: bold; color: #007bff; font-size: 14px; margin-bottom: 4px; }
        .glossary-desc { font-size: 12.5px; color: #495057; line-height: 1.45; }
    </style>
</head>
<body>
    <h1>SQL Server Phase 3: Database Workload Attribution</h1>
    <div class="meta-text">Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | Target Instances: $($SqlInstances -join ', ')</div>
"@

foreach ($instance in $SqlInstances) {
    Write-Host "Analyzing Database Workload Attribution on [$instance] ..." -ForegroundColor Cyan

    $fastAttributionQuery = @"
SET NOCOUNT ON;
SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;

-- 1. I/O Virtual File Stats
IF OBJECT_ID('tempdb..#IoSummary') IS NOT NULL DROP TABLE #IoSummary;
SELECT 
    vfs.database_id,
    SUM(vfs.num_of_reads) AS TotalReads,
    SUM(vfs.num_of_writes) AS TotalWrites,
    CAST(SUM(vfs.num_of_bytes_read + vfs.num_of_bytes_written) / 1024.0 / 1024.0 AS DECIMAL(14,2)) AS TotalIOMB,
    CASE WHEN SUM(vfs.num_of_reads) = 0 THEN 0 ELSE CAST(SUM(vfs.io_stall_read_ms) * 1.0 / SUM(vfs.num_of_reads) AS DECIMAL(10,2)) END AS AvgReadLatency_ms,
    CASE WHEN SUM(vfs.num_of_writes) = 0 THEN 0 ELSE CAST(SUM(vfs.io_stall_write_ms) * 1.0 / SUM(vfs.num_of_writes) AS DECIMAL(10,2)) END AS AvgWriteLatency_ms,
    CAST(100.0 * SUM(vfs.io_stall) / NULLIF(SUM(SUM(vfs.io_stall)) OVER(), 0) AS DECIMAL(5,2)) AS TotalStallPercent
INTO #IoSummary
FROM sys.dm_io_virtual_file_stats(NULL, NULL) vfs
GROUP BY vfs.database_id;

-- 2. Active User Sessions
IF OBJECT_ID('tempdb..#SessionSummary') IS NOT NULL DROP TABLE #SessionSummary;
SELECT 
    database_id,
    COUNT(*) AS ActiveSessionCount
INTO #SessionSummary
FROM sys.dm_exec_sessions
WHERE is_user_process = 1
GROUP BY database_id;

-- 3. Database File Size Total (from master_files)
IF OBJECT_ID('tempdb..#FileSizeSummary') IS NOT NULL DROP TABLE #FileSizeSummary;
SELECT 
    database_id,
    CAST(SUM(size) * 8.0 / 1024.0 AS DECIMAL(14,2)) AS AllocatedDiskMB
INTO #FileSizeSummary
FROM sys.master_files
GROUP BY database_id;

-- Output 1: Consolidated Attribution Matrix
SELECT 
    d.name AS DatabaseName,
    d.state_desc AS [State],
    ISNULL(fs.AllocatedDiskMB, 0) AS AllocatedDiskMB,
    ISNULL(io.TotalIOMB, 0) AS TotalIOMB,
    ISNULL(io.AvgReadLatency_ms, 0) AS AvgReadLatency_ms,
    ISNULL(io.AvgWriteLatency_ms, 0) AS AvgWriteLatency_ms,
    ISNULL(io.TotalStallPercent, 0) AS TotalStallPercent,
    ISNULL(s.ActiveSessionCount, 0) AS ActiveSessionCount
FROM sys.databases d
LEFT JOIN #IoSummary io       ON d.database_id = io.database_id
LEFT JOIN #SessionSummary s   ON d.database_id = s.database_id
LEFT JOIN #FileSizeSummary fs ON d.database_id = fs.database_id
ORDER BY ISNULL(io.TotalStallPercent, 0) DESC;

-- Output 2: Top 10 Most Expensive Queries
SELECT TOP 10
    ISNULL(DB_NAME(CAST(qt.dbid AS INT)), 'Ad-Hoc / TempDB') AS DatabaseName,
    SUBSTRING(qt.text, (qs.statement_start_offset/2)+1,
        ((CASE qs.statement_end_offset
            WHEN -1 THEN DATALENGTH(qt.text)
            ELSE qs.statement_end_offset
         END - qs.statement_start_offset)/2) + 1) AS StatementText,
    qs.execution_count AS ExecutionCount,
    CAST(qs.total_worker_time / 1000.0 AS DECIMAL(14,2)) AS TotalCPU_ms,
    CAST((qs.total_worker_time / 1000.0) / NULLIF(qs.execution_count,0) AS DECIMAL(14,2)) AS AvgCPU_ms,
    CAST(qs.total_elapsed_time / 1000.0 AS DECIMAL(14,2)) AS TotalDuration_ms,
    qs.total_logical_reads AS TotalLogicalReads,
    qs.total_physical_reads AS TotalPhysicalReads,
    qs.last_execution_time AS LastExecuted
FROM sys.dm_exec_query_stats qs
CROSS APPLY sys.dm_exec_sql_text(qs.sql_handle) qt
ORDER BY qs.total_worker_time DESC;
"@

    $ds = Invoke-SqlQuery -ServerInstance $instance -Query $fastAttributionQuery

    if ($ds -and $ds.Tables.Count -ge 2) {
        $dbWorkload = $ds.Tables[0]
        $topQueries = $ds.Tables[1]

        # 1. Workload Attribution Table
        $workloadRowsHtml = ""
        foreach ($row in $dbWorkload.Rows) {
            $dbName = [string]$row.DatabaseName
            $diskMb = [decimal]$row.AllocatedDiskMB
            $ioMb = [decimal]$row.TotalIOMB
            $rLat = [decimal]$row.AvgReadLatency_ms
            $wLat = [decimal]$row.AvgWriteLatency_ms
            $stallPct = [decimal]$row.TotalStallPercent
            $sess = [int]$row.ActiveSessionCount

            $status = 'GREEN'
            $tags = @()

            if ($stallPct -gt 40) { $tags += "Dominating I/O Stalls ($stallPct%)" }
            if ($rLat -gt 20 -or $wLat -gt 15) { 
                $tags += "Latency Bottleneck ($rLat ms R / $wLat ms W)"
                $status = 'RED'
            } elseif ($rLat -gt 15 -or $wLat -gt 5) {
                $status = 'YELLOW'
            }

            $badgeText = if ($tags.Count -gt 0) { "$status " + ($tags -join ' | ') } else { "Normal" }

            $workloadRowsHtml += "<tr>
                <td><strong>$dbName</strong></td>
                <td>$diskMb MB</td>
                <td>$ioMb MB</td>
                <td>$rLat ms</td>
                <td>$wLat ms</td>
                <td>$stallPct %</td>
                <td>$sess</td>
                <td>$(Get-StatusBadge -Level $status -Text $badgeText)</td>
            </tr>"
        }

        # 2. Top 10 Queries Table
        $queryRowsHtml = ""
        foreach ($q in $topQueries.Rows) {
            $qDb = [string]$q.DatabaseName
            $sqlText = [System.Security.SecurityElement]::Escape(([string]$q.StatementText).Trim())
            $execCount = [int64]$q.ExecutionCount
            $totCpu = [decimal]$q.TotalCPU_ms
            $avgCpu = [decimal]$q.AvgCPU_ms
            $totDur = [decimal]$q.TotalDuration_ms
            $logReads = [int64]$q.TotalLogicalReads
            $physReads = [int64]$q.TotalPhysicalReads
            $lastRun = [string]$q.LastExecuted

            $queryRowsHtml += "<tr>
                <td><strong>$qDb</strong></td>
                <td><div class='code-box'>$sqlText</div></td>
                <td>$execCount</td>
                <td>$totCpu ms</td>
                <td>$avgCpu ms</td>
                <td>$totDur ms</td>
                <td>$logReads</td>
                <td>$physReads</td>
                <td>$lastRun</td>
            </tr>"
        }

        $reportHtml += @"
        <div class="card">
            <h2>Instance: $instance</h2>

            <h3>Database Workload & I/O Attribution Matrix</h3>
            <table>
                <tr>
                    <th>Database</th>
                    <th>Total Database Size</th>
                    <th>Total I/O Volume</th>
                    <th>Avg Read Latency</th>
                    <th>Avg Write Latency</th>
                    <th>Share of I/O Stalls</th>
                    <th>User Sessions</th>
                    <th>Workload Evaluation</th>
                </tr>
                $workloadRowsHtml
            </table>

            <h3>Top 10 Most Expensive Queries (by Total CPU Consumption)</h3>
            <table>
                <tr>
                    <th>Database</th>
                    <th>Statement Text</th>
                    <th>Execution Count</th>
                    <th>Total CPU (ms)</th>
                    <th>Avg CPU (ms)</th>
                    <th>Total Duration (ms)</th>
                    <th>Logical Reads</th>
                    <th>Physical Reads</th>
                    <th>Last Executed</th>
                </tr>
                $queryRowsHtml
            </table>
        </div>
"@
    }
    else {
        $reportHtml += @"
        <div class="card">
            <h2>Instance: $instance</h2>
            <p style='color:red;'>Failed to retrieve database workload metrics. Verify SQL connectivity and permissions.</p>
        </div>
"@
    }
}

# Glossary & Explanatory Guide
$reportHtml += @"
    <div class="glossary-card">
        <h2>Phase 3: Workload Attribution Guide & Interpretation</h2>
        
        <div class="glossary-item">
            <div class="glossary-title">Share of I/O Stalls (%)</div>
            <div class="glossary-desc">
                <strong>Why it matters:</strong> Derived from <code>sys.dm_io_virtual_file_stats</code>, this isolates exactly which database is responsible for disk queue congestion. If a single database (e.g., <code>CM_SMR</code> or <code>SUSDB</code>) accounts for > 50% of the total cumulative stalls on the instance, it is the primary culprit behind storage contention.
            </div>
        </div>

        <div class="glossary-item">
            <div class="glossary-title">Read/Write Latencies (ms)</div>
            <div class="glossary-desc">
                <strong>Why it matters:</strong> Read latencies above 20ms and write latencies above 10-15ms indicate storage subsystem saturation. High write latencies directly delay synchronous transaction log commits (<code>WRITELOG</code> waits).
            </div>
        </div>

        <div class="glossary-item">
            <div class="glossary-title">Top 10 Expensive Statements</div>
            <div class="glossary-desc">
                <strong>Why it matters:</strong> Pinpoints the individual queries commanding the largest cumulative CPU and read volume. Statements with high logical reads per execution are prime candidates for index optimization or query tuning.
            </div>
        </div>
    </div>
"@

$reportHtml += @"
</body>
</html>
"@

$reportHtml | Out-File -FilePath $OutputPath -Encoding utf8
Write-Host "Phase 3 Attribution Report successfully generated at: $OutputPath" -ForegroundColor Green