param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('render-hashes', 'ocr')]
    [string]$Action,

    [string]$InputPath = '',
    [string]$BatchManifestPath = '',

    [int]$ScaleWidth = 512,
    [int]$MaxPages = 50
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

Add-Type -AssemblyName System.Runtime.WindowsRuntime
[void][Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
[void][Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
[void][Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.BitmapTransform, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.BitmapRotation, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.BitmapPixelFormat, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.BitmapAlphaMode, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.ExifOrientationMode, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.ColorManagementMode, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
[void][Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
[void][Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime]
[void][Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType = WindowsRuntime]

$script:AsTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]
$script:AsTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
})[0]

function Await-Op($op, [Type]$resultType) {
    $task = $script:AsTaskGeneric.MakeGenericMethod($resultType).Invoke($null, @($op))
    $task.Wait() | Out-Null
    return $task.Result
}

function Await-Act($act) {
    $task = $script:AsTaskAction.Invoke($null, @($act))
    $task.Wait() | Out-Null
}

function Get-GrayHash([Windows.Graphics.Imaging.BitmapDecoder]$decoder, [int]$targetWidth) {
    $w = [int]$decoder.PixelWidth
    $h = [int]$decoder.PixelHeight
    if ($w -le 0 -or $h -le 0) { return '' }
    $scale = [math]::Min(1.0, ([double]$targetWidth) / [double][math]::Max($w, $h))
    $sw = [math]::Max(1, [int][math]::Round($w * $scale))
    $sh = [math]::Max(1, [int][math]::Round($h * $scale))
    $transform = [Windows.Graphics.Imaging.BitmapTransform]::new()
    $transform.ScaledWidth = [uint32]$sw
    $transform.ScaledHeight = [uint32]$sh
    $provider = Await-Op ($decoder.GetPixelDataAsync(
        [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8,
        [Windows.Graphics.Imaging.BitmapAlphaMode]::Ignore,
        $transform,
        [Windows.Graphics.Imaging.ExifOrientationMode]::RespectExifOrientation,
        [Windows.Graphics.Imaging.ColorManagementMode]::DoNotColorManage
    )) ([Windows.Graphics.Imaging.PixelDataProvider])
    $bgra = $provider.DetachPixelData()
    $pixelCount = $sw * $sh
    $gray = New-Object byte[] ($pixelCount + 8)
    [BitConverter]::GetBytes($sw).CopyTo($gray, 0)
    [BitConverter]::GetBytes($sh).CopyTo($gray, 4)
    for ($i = 0; $i -lt $pixelCount; $i++) {
        $off = $i * 4
        $b = [int]$bgra[$off]
        $g = [int]$bgra[$off + 1]
        $r = [int]$bgra[$off + 2]
        $gray[$i + 8] = [byte](($r * 77 + $g * 150 + $b * 29) -shr 8)
    }
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $digest = $sha.ComputeHash($gray)
        return ([BitConverter]::ToString($digest)).Replace('-', '').ToLowerInvariant()
    } finally {
        $sha.Dispose()
    }
}

function Get-OcrFieldScore([string]$text) {
    if (-not $text) { return @{ hits = 0; chars = 0; score = 0 } }
    $compact = ($text -replace '\s+', '')
    $chars = $compact.Length
    if ($chars -eq 0) { return @{ hits = 0; chars = 0; score = 0 } }
    $hits = 0
    if ($compact -match '(199|20[0-9])\d[-/.年一—–](0?[1-9]|1[0-2])[-/.月一—–](0?[1-9]|[12]\d|3[01])') { $hits++ }
    if ($compact -match '(记|银|现|转|收|付|凭)(字?[-#第一—–]?\d{1,6}号?)') { $hits++ }
    if ($compact -match '\d+[.．。]\d{2}') { $hits++ }
    if ($compact -match '登记证|行驶证|不动产权|房屋所有权|房产证|发票|记账凭证|付款凭证|转账凭证|收款凭证|合同') { $hits++ }
    return @{ hits = $hits; chars = $chars; score = ($hits * 100 + $chars) }
}

function Invoke-OcrOnDecoder([Windows.Graphics.Imaging.BitmapDecoder]$decoder, $engine) {
    if ($null -eq $engine) { return @{ ok = $false; text = ''; rotation = 0; reason = 'ocr_engine_unavailable' } }
    $rotations = @(
        @{ deg = 0;   val = [Windows.Graphics.Imaging.BitmapRotation]::None },
        @{ deg = 90;  val = [Windows.Graphics.Imaging.BitmapRotation]::Clockwise90Degrees },
        @{ deg = 270; val = [Windows.Graphics.Imaging.BitmapRotation]::Clockwise270Degrees },
        @{ deg = 180; val = [Windows.Graphics.Imaging.BitmapRotation]::Clockwise180Degrees }
    )
    $bestText = ''
    $bestDeg = 0
    $bestScore = -1
    foreach ($rot in $rotations) {
        $tf = [Windows.Graphics.Imaging.BitmapTransform]::new()
        $tf.Rotation = $rot.val
        $sbmp = Await-Op ($decoder.GetSoftwareBitmapAsync(
            [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8,
            [Windows.Graphics.Imaging.BitmapAlphaMode]::Ignore,
            $tf,
            [Windows.Graphics.Imaging.ExifOrientationMode]::RespectExifOrientation,
            [Windows.Graphics.Imaging.ColorManagementMode]::DoNotColorManage
        )) ([Windows.Graphics.Imaging.SoftwareBitmap])
        try {
            $res = Await-Op ($engine.RecognizeAsync($sbmp)) ([Windows.Media.Ocr.OcrResult])
            $txt = [string]$res.Text
        } finally {
            $sbmp.Dispose()
        }
        $m = Get-OcrFieldScore $txt
        if ($m.score -gt $bestScore) {
            $bestScore = $m.score
            $bestText = $txt
            $bestDeg = $rot.deg
        }
        # Early stop on 0 deg when clear text with key fields is already extracted.
        if ($rot.deg -eq 0 -and $m.chars -ge 12 -and $m.hits -ge 1) {
            break
        }
        if ($rot.deg -ne 0 -and $m.hits -ge 2 -and $m.chars -ge 12) {
            break
        }
    }
    return @{ ok = $true; text = $bestText; rotation = $bestDeg; reason = $null }
}

function Process-OneFile([string]$filePath, [string]$act, $engine, [string]$langTag, [int]$scaleW, [int]$maxP) {
    try {
        $resolved = (Resolve-Path -LiteralPath $filePath).Path
        $ext = [System.IO.Path]::GetExtension($resolved).ToLowerInvariant()
        $pagesOut = New-Object System.Collections.ArrayList
        $totalPages = 0
        $truncated = $false
        $storageFile = Await-Op ([Windows.Storage.StorageFile]::GetFileFromPathAsync($resolved)) ([Windows.Storage.StorageFile])

        if ($ext -eq '.pdf') {
            $pdf = Await-Op ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($storageFile)) ([Windows.Data.Pdf.PdfDocument])
            $totalPages = [int]$pdf.PageCount
            $limit = [math]::Min($totalPages, $maxP)
            if ($totalPages -gt $maxP) { $truncated = $true }
            for ($idx = 0; $idx -lt $limit; $idx++) {
                $pageNum = $idx + 1
                $page = $pdf.GetPage([uint32]$idx)
                $mem = [Windows.Storage.Streams.InMemoryRandomAccessStream]::new()
                try {
                    $opts = [Windows.Data.Pdf.PdfPageRenderOptions]::new()
                    $size = $page.Size
                    if ($act -eq 'ocr') {
                        $target = [math]::Min(2200, [math]::Max(1200, [int][math]::Round($size.Width * 2)))
                    } else {
                        $target = $scaleW
                    }
                    if ($size.Width -gt 0 -and $size.Height -gt 0) {
                        if ($size.Width -ge $size.Height) {
                            $opts.DestinationWidth = [uint32]$target
                        } else {
                            $opts.DestinationHeight = [uint32]$target
                        }
                    }
                    Await-Act ($page.RenderToStreamAsync($mem, $opts))
                    $mem.Seek(0)
                    $decoder = Await-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($mem)) ([Windows.Graphics.Imaging.BitmapDecoder])
                    $hash = Get-GrayHash $decoder $scaleW
                    $entry = [ordered]@{
                        page = $pageNum
                        renderHash = $hash
                    }
                    if ($act -eq 'ocr') {
                        $ocr = Invoke-OcrOnDecoder $decoder $engine
                        $entry['ocrOk'] = $ocr.ok
                        $entry['text'] = $ocr.text
                        $entry['rotation'] = $ocr.rotation
                        if ($ocr.reason) { $entry['reason'] = $ocr.reason }
                    }
                    [void]$pagesOut.Add($entry)
                } catch {
                    [void]$pagesOut.Add([ordered]@{
                        page = $pageNum
                        renderHash = ''
                        error = $_.Exception.GetType().Name
                    })
                } finally {
                    $mem.Dispose()
                    $page.Dispose()
                }
            }
        } else {
            $totalPages = 1
            $stream = Await-Op ($storageFile.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
            try {
                $decoder = Await-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
                $hash = Get-GrayHash $decoder $scaleW
                $entry = [ordered]@{
                    page = 1
                    renderHash = $hash
                }
                if ($act -eq 'ocr') {
                    $ocr = Invoke-OcrOnDecoder $decoder $engine
                    $entry['ocrOk'] = $ocr.ok
                    $entry['text'] = $ocr.text
                    $entry['rotation'] = $ocr.rotation
                    if ($ocr.reason) { $entry['reason'] = $ocr.reason }
                }
                [void]$pagesOut.Add($entry)
            } finally {
                $stream.Dispose()
            }
        }
        return [ordered]@{
            ok = $true
            action = $act
            engine = 'winrt'
            language = $langTag
            totalPages = $totalPages
            truncated = $truncated
            pages = @($pagesOut)
        }
    } catch {
        return [ordered]@{
            ok = $false
            action = $act
            engine = 'winrt'
            reason = $_.Exception.GetType().Name
            totalPages = $null
            truncated = $false
            pages = @()
        }
    }
}

$engine = $null
$langTag = $null
if ($Action -eq 'ocr') {
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    if ($null -ne $engine) {
        $langTag = [string]$engine.RecognizerLanguage.LanguageTag
    }
}

if ($BatchManifestPath) {
    $manifest = Get-Content -LiteralPath $BatchManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $results = [ordered]@{}
    foreach ($item in @($manifest)) {
        $fid = [string]$item.fileId
        $fpath = [string]$item.path
        $results[$fid] = Process-OneFile $fpath $Action $engine $langTag $ScaleWidth $MaxPages
    }
    Write-Output ([ordered]@{ ok = $true; results = $results } | ConvertTo-Json -Depth 7 -Compress)
} elseif ($InputPath) {
    $res = Process-OneFile $InputPath $Action $engine $langTag $ScaleWidth $MaxPages
    Write-Output ($res | ConvertTo-Json -Depth 6 -Compress)
} else {
    throw 'Either -InputPath or -BatchManifestPath is required.'
}
