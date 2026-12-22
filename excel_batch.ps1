param(
    [Parameter(Mandatory)][ValidateSet('fill-batch', 'recalc', 'recalc-batch')]$Action,
    [string]$ManifestPath,
    [string]$WorkbookPath,
    [string]$OutputPath,
    [switch]$SkipFormulaAudit
)


$ErrorActionPreference = 'Stop'
$script:VbLoaded = $false

. (Join-Path $PSScriptRoot 'excel_com_common.ps1')

$totalSw = [Diagnostics.Stopwatch]::StartNew()
if (-not [Type]::GetTypeFromProgID('Excel.Application')) {
    throw '此电脑未安装桌面版 Microsoft Excel。'
}

$excel = $null
$results = [System.Collections.Generic.List[object]]::new()
$overallOk = $true

try {
    $excel = New-ExcelApp

    if ($Action -eq 'fill-batch') {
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
                $itemSw.Stop()
                $overallOk = $false
                $results.Add([pscustomobject][ordered]@{
                    index        = $i
                    templatePath = Resolve-FullPath ([string]$job.templatePath)
                    outputPath   = Resolve-FullPath ([string]$job.outputPath)
                    ok           = $false
                    error        = $_.Exception.Message
                    elapsedMs    = [int]$itemSw.ElapsedMilliseconds
                })
            }
        }
    } elseif ($Action -eq 'recalc-batch') {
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
                $recRes = Invoke-RecalcJob $excel $wp $op ([bool]$SkipFormulaAudit)
                if (-not $recRes.ok) { $overallOk = $false }
                $results.Add($recRes)
            } catch {
                $itemSw.Stop()
                $overallOk = $false
                $results.Add([pscustomobject][ordered]@{
                    workbookPath = Resolve-FullPath $wp
                    outputPath   = if ($op) { Resolve-FullPath $op } else { Resolve-FullPath $wp }
                    ok           = $false
                    error        = $_.Exception.Message
                    elapsedMs    = [int]$itemSw.ElapsedMilliseconds
                })
            }
        }
    } else {
        $recRes = Invoke-RecalcJob $excel $WorkbookPath $OutputPath ([bool]$SkipFormulaAudit)
        if (-not $recRes.ok) { $overallOk = $false }
        $results.Add($recRes)
    }
} finally {
    Close-ExcelApp $excel
    $excel = $null
}

$totalSw.Stop()
$payload = [ordered]@{
    ok        = $overallOk
    action    = $Action
    elapsedMs = [int]$totalSw.ElapsedMilliseconds
    results   = @($results)
}
Write-Output ($payload | ConvertTo-Json -Depth 10)
if (-not $overallOk) { exit 1 }
exit 0
