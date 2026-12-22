# excel_daemon.ps1 — 按需常驻、单线程串行 Excel COM 守护进程
# 严格兼容 Windows PowerShell 5.1；命名管道仅允许当前 Windows 用户 SID 访问。
param(
    [Parameter(Mandatory)][string]$PipeName,
    [int]$IdleTimeoutSeconds = 180,
    [string]$StateFile
)

$ErrorActionPreference = 'Stop'
$script:VbLoaded = $false

. (Join-Path $PSScriptRoot 'excel_com_common.ps1')

if ([string]::IsNullOrWhiteSpace($PipeName)) {
    throw 'PipeName 不能为空。'
}
if ($IdleTimeoutSeconds -lt 1) {
    $IdleTimeoutSeconds = 1
}

function New-DaemonPipeServer([string]$Name) {
    $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User
    $security = [System.IO.Pipes.PipeSecurity]::new()
    $rule = [System.IO.Pipes.PipeAccessRule]::new(
        $sid,
        [System.IO.Pipes.PipeAccessRights]::FullControl,
        [System.Security.AccessControl.AccessControlType]::Allow
    )
    $security.AddAccessRule($rule)
    # maxNumberOfServerInstances = 1：严格单线程串行，禁止并发 Excel COM 实例。
    return [System.IO.Pipes.NamedPipeServerStream]::new(
        $Name,
        [System.IO.Pipes.PipeDirection]::InOut,
        1,
        [System.IO.Pipes.PipeTransmissionMode]::Byte,
        [System.IO.Pipes.PipeOptions]::Asynchronous,
        65536,
        65536,
        $security
    )
}

function Test-ExcelComAlive($excel) {
    if ($null -eq $excel) { return $false }
    try {
        $version = $excel.Version
        if ($null -eq $version) { return $false }
        if ([string]::IsNullOrWhiteSpace([string]$version)) { return $false }
        return $true
    } catch {
        return $false
    }
}

function Test-SevereComError($err) {
    $ex = $null
    if ($err -is [System.Management.Automation.ErrorRecord]) {
        $ex = $err.Exception
    } elseif ($err -is [System.Exception]) {
        $ex = $err
    }
    while ($null -ne $ex) {
        $code = 0
        try { $code = [int]$ex.HResult } catch { $code = 0 }
        if ($code -eq -2147023174 -or $code -eq -2147417848) { return $true }
        try {
            $message = [string]$ex.Message
            if ($message -match '0x800706BA|0x80010108|RPC_S_SERVER_UNAVAILABLE|RPC_E_DISCONNECTED|远程过程调用失败|被调用方已断开|被呼叫方拒绝呼叫') {
                return $true
            }
        } catch {}
        try { $ex = $ex.InnerException } catch { $ex = $null }
    }
    return $false
}

function Send-JsonLine($stream, $payload) {
    $json = $payload | ConvertTo-Json -Depth 12 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json + "`n")
    $stream.Write($bytes, 0, $bytes.Length)
    $stream.Flush()
    try { $stream.WaitForPipeDrain() } catch {}
}

function Invoke-DaemonFillBatch($excel, [string]$ManifestPath) {
    $results = [System.Collections.Generic.List[object]]::new()
    $overallOk = $true
    $manifestFull = Resolve-FullPath $ManifestPath
    if ([string]::IsNullOrWhiteSpace($manifestFull) -or -not [IO.File]::Exists($manifestFull)) {
        throw ('找不到任务清单 ManifestPath：' + $ManifestPath)
    }
    $manifest = Get-Content -LiteralPath $manifestFull -Raw -Encoding UTF8 | ConvertFrom-Json
    $jobs = @(if ($null -ne $manifest.PSObject.Properties['jobs'] -and $null -ne $manifest.jobs) { $manifest.jobs })
    if ($jobs.Count -eq 0) {
        throw 'Manifest 中没有待处理的 jobs。'
    }
    for ($i = 0; $i -lt $jobs.Count; $i++) {
        $job = $jobs[$i]
        $itemSw = [Diagnostics.Stopwatch]::StartNew()
        try {
            $res = Invoke-BatchJob $excel $job $i
            if (-not $res.ok) { $overallOk = $false }
            $results.Add($res)
        } catch {
            $caught = $_
            if (Test-SevereComError $caught) { throw }
            $itemSw.Stop()
            $overallOk = $false
            $results.Add([pscustomobject][ordered]@{
                index        = $i
                templatePath = Resolve-FullPath ([string]$job.templatePath)
                outputPath   = Resolve-FullPath ([string]$job.outputPath)
                ok           = $false
                error        = $caught.Exception.Message
                elapsedMs    = [int]$itemSw.ElapsedMilliseconds
            })
        }
    }
    return [pscustomobject][ordered]@{
        ok      = $overallOk
        results = @($results)
    }
}

function Invoke-DaemonRecalc($excel, [string]$WorkbookPath, [string]$OutputPath, [bool]$SkipFormulaAudit) {
    $results = [System.Collections.Generic.List[object]]::new()
    $overallOk = $true
    $itemSw = [Diagnostics.Stopwatch]::StartNew()
    try {
        $recRes = Invoke-RecalcJob $excel $WorkbookPath $OutputPath $SkipFormulaAudit
        if (-not $recRes.ok) { $overallOk = $false }
        $results.Add($recRes)
    } catch {
        $caught = $_
        if (Test-SevereComError $caught) { throw }
        $itemSw.Stop()
        $overallOk = $false
        $results.Add([pscustomobject][ordered]@{
            workbookPath = Resolve-FullPath $WorkbookPath
            outputPath   = if ($OutputPath) { Resolve-FullPath $OutputPath } else { Resolve-FullPath $WorkbookPath }
            ok           = $false
            error        = $caught.Exception.Message
            elapsedMs    = [int]$itemSw.ElapsedMilliseconds
        })
    }
    return [pscustomobject][ordered]@{
        ok      = $overallOk
        results = @($results)
    }
}

function Invoke-DaemonRecalcBatch($excel, [string]$ManifestPath, [bool]$SkipFormulaAudit) {
    $results = [System.Collections.Generic.List[object]]::new()
    $overallOk = $true
    $manifestFull = Resolve-FullPath $ManifestPath
    if ([string]::IsNullOrWhiteSpace($manifestFull) -or -not [IO.File]::Exists($manifestFull)) {
        throw ('找不到任务清单 ManifestPath：' + $ManifestPath)
    }
    $manifest = Get-Content -LiteralPath $manifestFull -Raw -Encoding UTF8 | ConvertFrom-Json
    $items = @(if ($null -ne $manifest.PSObject.Properties['workbooks'] -and $null -ne $manifest.workbooks) { $manifest.workbooks } elseif ($null -ne $manifest.PSObject.Properties['jobs'] -and $null -ne $manifest.jobs) { $manifest.jobs })
    if ($items.Count -eq 0) {
        throw 'Manifest 中没有待重算的 workbooks。'
    }
    for ($i = 0; $i -lt $items.Count; $i++) {
        $entry = $items[$i]
        $wp = if ($entry -is [string]) { $entry } else { [string]$entry.workbookPath }
        $op = if ($entry -is [string]) { '' } else { [string]$entry.outputPath }
        $itemSw = [Diagnostics.Stopwatch]::StartNew()
        try {
            $recRes = Invoke-RecalcJob $excel $wp $op $SkipFormulaAudit
            if (-not $recRes.ok) { $overallOk = $false }
            $results.Add($recRes)
        } catch {
            $caught = $_
            if (Test-SevereComError $caught) { throw }
            $itemSw.Stop()
            $overallOk = $false
            $results.Add([pscustomobject][ordered]@{
                workbookPath = Resolve-FullPath $wp
                outputPath   = if ($op) { Resolve-FullPath $op } else { Resolve-FullPath $wp }
                ok           = $false
                error        = $caught.Exception.Message
                elapsedMs    = [int]$itemSw.ElapsedMilliseconds
            })
        }
    }
    return [pscustomobject][ordered]@{
        ok      = $overallOk
        results = @($results)
    }
}

$startedAt = Get-Date
$startedAtText = $startedAt.ToString('yyyy-MM-ddTHH:mm:ss.fffK')
$stateFull = ''
if (-not [string]::IsNullOrWhiteSpace($StateFile)) {
    $stateFull = Resolve-FullPath $StateFile
}
$excel = $null
$excelPid = $null
$excelProcess = $null
$jobsCompleted = 0
$lastActivity = [DateTime]::UtcNow
$running = $false
$exitCode = 0

try {
    if (-not [Type]::GetTypeFromProgID('Excel.Application')) {
        throw '此电脑未安装桌面版 Microsoft Excel。'
    }
    $excel = New-ExcelApp
    $excelPid = Get-ExcelProcessId $excel
    if ($null -ne $excelPid) {
        try { $excelProcess = [Diagnostics.Process]::GetProcessById([int]$excelPid) } catch { $excelProcess = $null }
    }

    if ($stateFull) {
        $stateDir = [IO.Path]::GetDirectoryName($stateFull)
        if ($stateDir -and -not [IO.Directory]::Exists($stateDir)) {
            [IO.Directory]::CreateDirectory($stateDir) | Out-Null
        }
        $statePayload = [ordered]@{
            pid                = $PID
            excelPid           = $excelPid
            pipeName           = $PipeName
            startedAt          = $startedAtText
            idleTimeoutSeconds = $IdleTimeoutSeconds
            running            = $true
        }
        [IO.File]::WriteAllText(
            $stateFull,
            ($statePayload | ConvertTo-Json -Compress),
            ([System.Text.UTF8Encoding]::new($false))
        )
    }

    $lastActivity = [DateTime]::UtcNow
    $running = $true
    while ($running) {
        $server = $null
        $response = $null
        $stopAfterResponse = $false
        $comDead = $false
        try {
            $server = New-DaemonPipeServer -Name $PipeName
            $iar = $server.BeginWaitForConnection($null, $null)
            $connected = $false
            while (-not $connected) {
                if ($iar.AsyncWaitHandle.WaitOne(500)) {
                    $connected = $true
                    break
                }
                if ((([DateTime]::UtcNow) - $lastActivity).TotalSeconds -ge $IdleTimeoutSeconds) {
                    break
                }
            }
            if (-not $connected) {
                $stopAfterResponse = $true
            } else {
                $server.EndWaitForConnection($iar)
                $line = $null
                $reader = $null
                try {
                    $reader = [System.IO.StreamReader]::new(
                        $server,
                        [System.Text.Encoding]::UTF8,
                        $false,
                        65536,
                        $true
                    )
                    $line = $reader.ReadLine()
                } catch {
                    $line = $null
                } finally {
                    if ($null -ne $reader) {
                        try { $reader.Dispose() } catch {}
                    }
                }

                if ($null -ne $line -and $line.Trim().Length -gt 0) {
                    $req = $null
                    try { $req = $line | ConvertFrom-Json } catch { $req = $null }
                    $action = ''
                    if ($null -ne $req -and $null -ne $req.PSObject.Properties['action']) {
                        $action = [string]$req.action
                    }

                    if ($null -eq $req -or [string]::IsNullOrWhiteSpace($action)) {
                        $response = [ordered]@{
                            ok     = $false
                            action = $action
                            error  = '无法解析请求 JSON 或缺少 action。'
                        }
                    } elseif ($action -eq 'ping') {
                        $response = [ordered]@{
                            ok                 = $true
                            action             = 'ping'
                            pid                = $PID
                            excelPid           = $excelPid
                            jobsCompleted      = $jobsCompleted
                            idleTimeoutSeconds = $IdleTimeoutSeconds
                            uptimeSeconds      = [int]((Get-Date) - $startedAt).TotalSeconds
                        }
                    } elseif ($action -eq 'status') {
                        $response = [ordered]@{
                            ok                 = $true
                            action             = 'status'
                            running            = $true
                            pipeName           = $PipeName
                            pid                = $PID
                            excelPid           = $excelPid
                            jobsCompleted      = $jobsCompleted
                            idleTimeoutSeconds = $IdleTimeoutSeconds
                            uptimeSeconds      = [int]((Get-Date) - $startedAt).TotalSeconds
                            startedAt          = $startedAtText
                        }
                    } elseif ($action -eq 'stop') {
                        $response = [ordered]@{
                            ok            = $true
                            action        = 'stop'
                            stopped       = $true
                            pid           = $PID
                            excelPid      = $excelPid
                            jobsCompleted = $jobsCompleted
                        }
                        $stopAfterResponse = $true
                    } elseif ($action -eq 'fill-batch' -or $action -eq 'recalc' -or $action -eq 'recalc-batch') {
                        $alive = Test-ExcelComAlive $excel
                        $comDead = -not $alive
                        $sw = [Diagnostics.Stopwatch]::StartNew()
                        if (-not $alive) {
                            $response = [ordered]@{
                                ok              = $false
                                action          = $action
                                elapsedMs       = 0
                                results         = @()
                                error           = 'Excel COM 已断开。'
                                comDisconnected = $true
                                viaDaemon       = $true
                                daemonPid       = $PID
                                excelPid        = $excelPid
                            }
                        } else {
                            try {
                                if ($action -eq 'fill-batch') {
                                    $payload = Invoke-DaemonFillBatch $excel ([string]$req.manifestPath)
                                } elseif ($action -eq 'recalc') {
                                    $skipAudit = $false
                                    if ($null -ne $req.PSObject.Properties['skipFormulaAudit']) {
                                        $skipAudit = [bool]$req.skipFormulaAudit
                                    }
                                    $outPath = ''
                                    if ($null -ne $req.PSObject.Properties['outputPath']) {
                                        $outPath = [string]$req.outputPath
                                    }
                                    $payload = Invoke-DaemonRecalc $excel ([string]$req.workbookPath) $outPath $skipAudit
                                } else {
                                    $skipAudit = $false
                                    if ($null -ne $req.PSObject.Properties['skipFormulaAudit']) {
                                        $skipAudit = [bool]$req.skipFormulaAudit
                                    }
                                    $payload = Invoke-DaemonRecalcBatch $excel ([string]$req.manifestPath) $skipAudit
                                }
                                $sw.Stop()
                                $jobsCompleted += @($payload.results).Count
                                $response = [ordered]@{
                                    ok        = [bool]$payload.ok
                                    action    = $action
                                    elapsedMs = [int]$sw.ElapsedMilliseconds
                                    results   = @($payload.results)
                                    viaDaemon = $true
                                    daemonPid = $PID
                                    excelPid  = $excelPid
                                }
                            } catch {
                                $sw.Stop()
                                $caught = $_
                                if (Test-SevereComError $caught) { $comDead = $true }
                                $response = [ordered]@{
                                    ok        = $false
                                    action    = $action
                                    elapsedMs = [int]$sw.ElapsedMilliseconds
                                    results   = @()
                                    error     = $caught.Exception.Message
                                    viaDaemon = $true
                                    daemonPid = $PID
                                    excelPid  = $excelPid
                                }
                                if ($comDead) { $response['comDisconnected'] = $true }
                            }
                        }
                        if (-not $comDead) {
                            if (-not (Test-ExcelComAlive $excel)) {
                                $comDead = $true
                                if ($null -ne $response) { $response['comDisconnected'] = $true }
                            }
                        }
                    } else {
                        $response = [ordered]@{
                            ok     = $false
                            action = $action
                            error  = ('未知 action：' + $action)
                        }
                    }

                    if ($null -ne $response) {
                        try {
                            Send-JsonLine $server $response
                        } catch {
                            $caught = $_
                            if (Test-SevereComError $caught) { $comDead = $true }
                        }
                    }
                }
            }
        } finally {
            if ($null -ne $server) {
                try { $server.Dispose() } catch {}
            }
        }

        if ($stopAfterResponse -or $comDead) {
            $running = $false
        } else {
            $lastActivity = [DateTime]::UtcNow
        }
    }
} catch {
    try { [Console]::Error.WriteLine($_.Exception.Message) } catch {}
    $exitCode = 1
} finally {
    Close-ExcelApp $excel
    $excel = $null
    if ($null -ne $excelProcess) {
        try {
            if (-not $excelProcess.HasExited) {
                if (-not $excelProcess.WaitForExit(5000)) {
                    try { $excelProcess.Kill() } catch {}
                    try { [void]$excelProcess.WaitForExit(5000) } catch {}
                }
            }
        } catch {}
        try { $excelProcess.Dispose() } catch {}
        $excelProcess = $null
    }
    if ($stateFull -and [IO.File]::Exists($stateFull)) {
        try { [IO.File]::Delete($stateFull) } catch {}
    }
}

try {
    [Diagnostics.Process]::GetCurrentProcess().Kill()
} catch {}
[Environment]::Exit($exitCode)
