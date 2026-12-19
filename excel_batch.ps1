param(
    [Parameter(Mandatory)][ValidateSet('fill-batch', 'recalc', 'recalc-batch')]$Action,
    [string]$ManifestPath,
    [string]$WorkbookPath,
    [string]$OutputPath,
    [switch]$SkipFormulaAudit
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName Microsoft.VisualBasic

function Resolve-FullPath([string]$PathValue) {
    if ([string]::IsNullOrWhiteSpace($PathValue)) { return '' }
    $base = (Get-Location).ProviderPath
    if ([IO.Path]::IsPathRooted($PathValue)) {
        return [IO.Path]::GetFullPath($PathValue)
    }
    return [IO.Path]::GetFullPath((Join-Path $base $PathValue))
}

function Release-ComRef($obj) {
    if ($null -ne $obj) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) } catch {}
    }
}

function Set-RangeValue2Bulk($range, [object[,]]$values) {
    [void][Microsoft.VisualBasic.Interaction]::CallByName(
        $range,
        'Value2',
        [Microsoft.VisualBasic.CallType]::Let,
        $values
    )
}

function Add-RectBatchBlocks([System.Collections.Generic.List[object]]$blocks, $ops, [bool]$isTextPool) {
    if ($ops.Count -eq 0) { return }
    $byRow = [System.Collections.Generic.SortedDictionary[int, System.Collections.Generic.SortedDictionary[int, object]]]::new()
    foreach ($op in $ops) {
        if (-not $byRow.ContainsKey($op.Row)) {
            $byRow[$op.Row] = [System.Collections.Generic.SortedDictionary[int, object]]::new()
        }
        $byRow[$op.Row][$op.Col] = $op
    }
    $activeBySpan = @{}
    foreach ($r in $byRow.Keys) {
        $colMap = $byRow[$r]
        $cols = @($colMap.Keys)
        $spans = [System.Collections.Generic.List[object]]::new()
        $spanStart = $cols[0]
        $spanEnd = $cols[0]
        for ($i = 1; $i -lt $cols.Count; $i++) {
            if ($cols[$i] -eq ($spanEnd + 1)) {
                $spanEnd = $cols[$i]
            } else {
                $spans.Add(@($spanStart, $spanEnd))
                $spanStart = $cols[$i]
                $spanEnd = $cols[$i]
            }
        }
        $spans.Add(@($spanStart, $spanEnd))

        $nextActive = @{}
        foreach ($sp in $spans) {
            $c0 = $sp[0]; $c1 = $sp[1]
            $key = "$c0`:$c1"
            $rowOps = @(for ($c = $c0; $c -le $c1; $c++) { $colMap[$c] })
            if ($activeBySpan.ContainsKey($key)) {
                $blk = $activeBySpan[$key]
                if ($blk.EndRow -eq ($r - 1) -and ($r - $blk.StartRow + 1) -le 2000) {
                    $blk.EndRow = $r
                    $blk.Rows.Add($rowOps)
                    $nextActive[$key] = $blk
                    continue
                }
                $blocks.Add($blk)
                $activeBySpan.Remove($key)
            }
            $newRows = [System.Collections.Generic.List[object]]::new()
            $newRows.Add($rowOps)
            $nextActive[$key] = [pscustomobject]@{
                StartRow = $r
                EndRow   = $r
                StartCol = $c0
                EndCol   = $c1
                IsText   = $isTextPool
                Rows     = $newRows
            }
        }
        foreach ($k in @($activeBySpan.Keys)) {
            if (-not $nextActive.ContainsKey($k)) {
                $blocks.Add($activeBySpan[$k])
            }
        }
        $activeBySpan = $nextActive
    }
    foreach ($k in $activeBySpan.Keys) {
        $blocks.Add($activeBySpan[$k])
    }
}

function New-ColumnSegment($sheet, [int]$cNum, [int]$r0, [int]$r1, [System.Collections.Generic.List[object]]$targetList) {
    if ($r1 -gt $r0) {
        $segRange = $sheet.Range($sheet.Cells.Item($r0, $cNum), $sheet.Cells.Item($r1, $cNum))
        $ha = $segRange.HasArray
        $hf = $segRange.HasFormula
        $mc = $segRange.MergeCells
        $vals = $segRange.Value2
        $noArray = ($ha -is [bool]) -and (-not $ha)
        $noFormula = ($hf -is [bool]) -and (-not $hf)
        $noMerge = ($mc -is [bool]) -and (-not $mc)
        $formulaRows = [System.Collections.Generic.HashSet[int]]::new()
        $checkFormulaPerCell = $false
        if ($noArray -and -not $noFormula) {
            $fRng = $null
            try { $fRng = $segRange.SpecialCells(-4123) } catch { $fRng = $null }
            if ($null -ne $fRng) {
                foreach ($area in $fRng.Areas) {
                    $aStart = [int]$area.Row
                    $aEnd = $aStart + [int]$area.Rows.Count - 1
                    for ($ar = $aStart; $ar -le $aEnd; $ar++) { [void]$formulaRows.Add($ar) }
                }
            } else {
                $checkFormulaPerCell = $true
            }
        }
        $targetList.Add([pscustomobject]@{
            StartRow            = $r0
            EndRow              = $r1
            NoArray             = $noArray
            NoFormula           = $noFormula
            NoMerge             = $noMerge
            CheckFormulaPerCell = $checkFormulaPerCell
            FormulaRows         = $formulaRows
            Values              = $vals
        })
    } else {
        $targetList.Add([pscustomobject]@{
            StartRow            = $r0
            EndRow              = $r1
            NoArray             = $false
            NoFormula           = $false
            NoMerge             = $false
            CheckFormulaPerCell = $true
            FormulaRows         = $null
            Values              = $null
        })
    }
}

function Find-ColumnSegment($segList, [int]$row) {
    $lo = 0; $hi = $segList.Count - 1
    while ($lo -le $hi) {
        $mid = [int](($lo + $hi) / 2)
        $seg = $segList[$mid]
        if ($row -lt $seg.StartRow) { $hi = $mid - 1 }
        elseif ($row -gt $seg.EndRow) { $lo = $mid + 1 }
        else { return $seg }
    }
    return $null
}

function Invoke-SheetPlan($sheet, $plan, [string]$sheetName, $notes) {
    if ($null -eq $plan) { return 0 }
    $ops = [System.Collections.Generic.List[object]]::new()
    $orderIdx = 0
    foreach ($item in $plan) {
        if ($null -eq $item -or $null -eq $item.cells) { continue }
        $r = [int]$item.row + 1
        foreach ($write in $item.cells) {
            $c = [int]$write.col + 1
            $hasPrev = ($null -ne $write.PSObject.Properties['previous'])
            $prevVal = if ($hasPrev) { [string]$write.previous } else { $null }
            $hasFormula = [bool]$write.formula
            $hasPrevFormula = [bool]($hasFormula -and $write.previousFormula)
            $isText = [bool]$write.text
            $hasNote = [bool]$write.note
            $ops.Add([pscustomobject]@{
                Order          = $orderIdx
                Row            = $r
                Col            = $c
                Write          = $write
                HasPrev        = $hasPrev
                PrevVal        = $prevVal
                HasFormula     = $hasFormula
                HasPrevFormula = $hasPrevFormula
                IsText         = $isText
                HasNote        = $hasNote
                IsMerged       = $false
                ForcePerCell   = $false
            })
            $orderIdx++
        }
    }
    if ($ops.Count -eq 0) { return 0 }

    $rowsByCol = @{}
    foreach ($op in $ops) {
        if (-not $rowsByCol.ContainsKey($op.Col)) {
            $rowsByCol[$op.Col] = [System.Collections.Generic.HashSet[int]]::new()
        }
        [void]$rowsByCol[$op.Col].Add($op.Row)
    }

    $segmentsByCol = @{}
    foreach ($col in $rowsByCol.Keys) {
        $sortedRows = @($rowsByCol[$col] | Sort-Object)
        $segList = [System.Collections.Generic.List[object]]::new()
        $segStart = $sortedRows[0]
        $segEnd = $sortedRows[0]
        for ($i = 1; $i -lt $sortedRows.Count; $i++) {
            $rv = $sortedRows[$i]
            if (($rv - $segEnd) -le 32 -and ($rv - $segStart) -lt 2000) {
                $segEnd = $rv
            } else {
                New-ColumnSegment $sheet $col $segStart $segEnd $segList
                $segStart = $rv
                $segEnd = $rv
            }
        }
        New-ColumnSegment $sheet $col $segStart $segEnd $segList
        $segmentsByCol[$col] = $segList
    }

    $seenCoords = @{}
    foreach ($op in $ops) {
        $coordKey = "$($op.Row),$($op.Col)"
        $isDup = $seenCoords.ContainsKey($coordKey)
        if ($isDup) {
            $seenCoords[$coordKey].ForcePerCell = $true
            $op.ForcePerCell = $true
        }
        $seg = Find-ColumnSegment $segmentsByCol[$op.Col] $op.Row
        $canFastCheck = (-not $isDup) -and ($null -ne $seg) -and ($seg.EndRow -gt $seg.StartRow) -and
            $seg.NoArray -and (-not $seg.CheckFormulaPerCell) -and (-not $op.HasPrevFormula) -and
            ($seg.NoFormula -or (-not $seg.FormulaRows.Contains($op.Row)))

        if ($canFastCheck) {
            $existingVal = $seg.Values[($op.Row - $seg.StartRow + 1), 1]
            $replace = $op.HasPrev -and ([string]$existingVal -ceq $op.PrevVal)
            if ($null -ne $existingVal -and !$replace) {
                $cell = $sheet.Cells.Item($op.Row, $op.Col)
                throw ('Excel 检查到目标格已有公式或内容 ' + $cell.Address() + '。')
            }
            if (-not $seg.NoMerge) {
                $cell = $sheet.Cells.Item($op.Row, $op.Col)
                $cellMerged = [bool]$cell.MergeCells
                if ($cellMerged -and $cell.MergeArea.Cells.Item(1, 1).Address() -ne $cell.Address()) {
                    throw ('Excel 检查到目标格是合并从属格 ' + $cell.Address() + '。')
                }
                $op.IsMerged = $cellMerged
            }
        } else {
            $cell = $sheet.Cells.Item($op.Row, $op.Col)
            $cellVal = $cell.Value2
            $replace = $op.HasPrev -and ([string]$cellVal -ceq $op.PrevVal)
            $cellHasFormula = [bool]$cell.HasFormula
            $replaceFormula = $op.HasPrevFormula -and $cellHasFormula -and
                ([string]$cell.Formula -ceq [string]$op.Write.previousFormula)
            if ([bool]$cell.HasArray -or (!$replaceFormula -and ($cellHasFormula -or ($null -ne $cellVal -and !$replace)))) {
                throw ('Excel 检查到目标格已有公式或内容 ' + $cell.Address() + '。')
            }
            $cellMerged = [bool]$cell.MergeCells
            if ($cellMerged -and $cell.MergeArea.Cells.Item(1, 1).Address() -ne $cell.Address()) {
                throw ('Excel 检查到目标格是合并从属格 ' + $cell.Address() + '。')
            }
            $op.IsMerged = $cellMerged
        }
        $seenCoords[$coordKey] = $op
    }

    $numericOps = [System.Collections.Generic.List[object]]::new()
    $textOps = [System.Collections.Generic.List[object]]::new()
    $perCellOps = [System.Collections.Generic.List[object]]::new()

    foreach ($op in $ops) {
        if ($op.ForcePerCell -or $op.HasFormula -or $op.HasNote -or $op.HasPrev -or $op.IsMerged) {
            $perCellOps.Add($op)
        } elseif ($op.IsText) {
            $txt = [string]$op.Write.value
            if ($txt.Length -le 250) { $textOps.Add($op) } else { $perCellOps.Add($op) }
        } else {
            $numericOps.Add($op)
        }
    }

    $blocks = [System.Collections.Generic.List[object]]::new()
    Add-RectBatchBlocks $blocks $numericOps $false
    Add-RectBatchBlocks $blocks $textOps $true

    foreach ($blk in $blocks) {
        $h = $blk.EndRow - $blk.StartRow + 1
        $w = $blk.EndCol - $blk.StartCol + 1
        if (($h * $w) -le 1) {
            $perCellOps.Add($blk.Rows[0][0])
            continue
        }
        $arr = New-Object 'object[,]' $h, $w
        for ($ri = 0; $ri -lt $h; $ri++) {
            $rowOps = $blk.Rows[$ri]
            for ($ci = 0; $ci -lt $w; $ci++) {
                $wItem = $rowOps[$ci].Write
                if ($blk.IsText) {
                    $arr[$ri, $ci] = "'" + [string]$wItem.value
                } else {
                    $arr[$ri, $ci] = [double]$wItem.value
                }
            }
        }
        $rng = $sheet.Range($sheet.Cells.Item($blk.StartRow, $blk.StartCol), $sheet.Cells.Item($blk.EndRow, $blk.EndCol))
        Set-RangeValue2Bulk $rng $arr
    }

    if ($perCellOps.Count -gt 0) {
        $orderedFallback = @($perCellOps | Sort-Object Order)
        foreach ($op in $orderedFallback) {
            $cell = $sheet.Cells.Item($op.Row, $op.Col)
            $write = $op.Write
            if ($op.HasFormula) { $cell.Formula = [string]$write.formula }
            elseif ($op.IsText) { $cell.Value2 = "'" + [string]$write.value }
            else { $cell.Value2 = [double]$write.value }
            if ($op.HasNote) {
                $notes.Add(@{ Sheet = $sheetName; Address = $cell.Address(); Text = [string]$write.note })
            }
        }
    }

    return $ops.Count
}

function Get-WorkbookFormulaAudit($book) {
    $formulaCount = 0
    $errors = [System.Collections.Generic.List[object]]::new()
    $errorCount = 0
    foreach ($ws in @($book.Worksheets)) {
        $fRange = $null
        try { $fRange = $ws.Cells.SpecialCells(-4123) } catch { $fRange = $null }
        if ($null -ne $fRange) {
            foreach ($area in $fRange.Areas) {
                try { $formulaCount += [long]$area.CountLarge } catch { $formulaCount += [long]$area.Count }
            }
        }
        $errRange = $null
        try { $errRange = $ws.Cells.SpecialCells(-4123, 16) } catch { $errRange = $null }
        if ($null -ne $errRange) {
            try { $errorCount += [long]$errRange.CountLarge } catch { $errorCount += [long]$errRange.Count }
            foreach ($area in $errRange.Areas) {
                $r0 = [int]$area.Row
                $r1 = $r0 + [int]$area.Rows.Count - 1
                $c0 = [int]$area.Column
                $c1 = $c0 + [int]$area.Columns.Count - 1
                for ($r = $r0; $r -le $r1; $r++) {
                    for ($c = $c0; $c -le $c1; $c++) {
                        if ($errors.Count -ge 200) { break }
                        $cell = $ws.Cells.Item($r, $c)
                        $errors.Add([pscustomobject]@{
                            sheet   = [string]$ws.Name
                            address = [string]$cell.Address($false, $false)
                            text    = [string]$cell.Text
                        })
                    }
                    if ($errors.Count -ge 200) { break }
                }
                if ($errors.Count -ge 200) { break }
            }
        }
    }
    return [pscustomobject]@{
        formulaCount = $formulaCount
        errorCount   = $errorCount
        errors       = @($errors)
    }
}

function Invoke-BatchJob($excel, $job, [int]$index) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $tplFull = Resolve-FullPath ([string]$job.templatePath)
    $outFull = Resolve-FullPath ([string]$job.outputPath)
    if ([string]::IsNullOrWhiteSpace($tplFull) -or -not [IO.File]::Exists($tplFull)) {
        throw ('找不到原模板文件：' + [string]$job.templatePath)
    }
    if ([string]::IsNullOrWhiteSpace($outFull)) {
        throw '未指定 outputPath。'
    }
    if ($tplFull -ieq $outFull) {
        throw 'outputPath 不能与 templatePath 相同，禁止修改原模板。'
    }
    $ext = [IO.Path]::GetExtension($tplFull).TrimStart('.').ToLowerInvariant()
    if ($ext -notin @('xlsx', 'xlsm')) {
        throw ('模板须为 XLSX 或 XLSM：' + $tplFull)
    }

    $stagingPath = Join-Path ([IO.Path]::GetTempPath()) ('excel_batch_' + [guid]::NewGuid().ToString('N') + '.' + $ext)
    $book = $null
    $origCalc = $null
    $calcSaved = $false
    $calcRestored = $false
    try {
        [IO.File]::Copy($tplFull, $stagingPath, $true)
        $book = $excel.Workbooks.Open($stagingPath, 0, $false)
        if ($book.ReadOnly) { throw 'Excel 以只读方式打开了模板副本。' }

        $origCalc = $excel.Calculation
        $calcSaved = $true
        $excel.Calculation = -4135

        $hasSheetsProp = ($null -ne $job.PSObject.Properties['sheets'] -and $null -ne $job.sheets)
        $tasks = @(if ($hasSheetsProp) { $job.sheets } else { $job })
        $notes = [System.Collections.Generic.List[object]]::new()
        $writtenCells = 0

        foreach ($task in $tasks) {
            $sheet = $book.Worksheets.Item([string]$task.sheet)
            try { $sheet.DisplayPageBreaks = $false } catch {}
            $count = [int]$task.insertCount
            if ($count -gt 0) {
                $first = [int]$task.insertRow
                $last = $first + $count - 1
                $width = [string]$task.insertWidth
                if ($width) {
                    if ($width -notmatch '^[A-Z]{1,3}$') { throw '无法识别插行范围。' }
                    $oldLast = $sheet.UsedRange.Row + $sheet.UsedRange.Rows.Count - 1
                    $spanRng = $sheet.Range(('A{0}:A{1}' -f $first, $oldLast)).EntireRow
                    $uniformHeight = $spanRng.RowHeight
                    $uniformHidden = $spanRng.Hidden
                    $needRowGeometry = ($uniformHeight -is [System.DBNull]) -or ($null -eq $uniformHeight) -or ($uniformHidden -is [System.DBNull]) -or ($uniformHidden -eq $true)
                    $geometry = @{}
                    if ($needRowGeometry) {
                        for ($r = $first; $r -le $oldLast; $r++) {
                            $row = $sheet.Range("A$r").EntireRow
                            $geometry[$r] = @($row.RowHeight, $row.Hidden)
                        }
                    }
                    $sheet.Range(('A{0}:{1}{2}' -f $first, $width, $last)).Insert(-4121, 0) | Out-Null
                    if (!$task.insertBlank) {
                        $source = $sheet.Range(('A{0}:{1}{0}' -f ($last + 1), $width))
                        $source.Copy($sheet.Range(('A{0}:{1}{2}' -f $first, $width, $last))) | Out-Null
                    }
                    if ($needRowGeometry) {
                        for ($r = $first; $r -le $oldLast + $count; $r++) {
                            $row = $sheet.Range("A$r").EntireRow
                            $expected = $geometry[[Math]::Max($first, $r - $count)]
                            if ($row.RowHeight -ne $expected[0]) { $row.RowHeight = $expected[0] }
                            if ($row.Hidden -ne $expected[1]) { $row.Hidden = $expected[1] }
                        }
                    }
                } else {
                    $sheet.Range(('A{0}:A{1}' -f $first, $last)).EntireRow.Insert(-4121) | Out-Null
                    $sourceRow = $sheet.Range(('A{0}' -f ($last + 1))).EntireRow
                    $sourceRow.Copy($sheet.Range(('A{0}:A{1}' -f $first, $last)).EntireRow) | Out-Null
                }
                if ($task.boundaries) {
                    foreach ($fix in $task.boundaries) {
                        $cell = $sheet.Range([string]$fix.address)
                        $formula = [string]$cell.Formula
                        $pattern = '(?<![\w.$!:])' + [regex]::Escape([string]$fix.expected).Replace(':', '\s*:\s*') + '(?![\w.$!:])'
                        $matches = [regex]::Matches($formula, $pattern, [Text.RegularExpressions.RegexOptions]::IgnoreCase)
                        if ($matches.Count -ne 1) { throw ('Excel 插行后无法核对合计公式 ' + $fix.address + '。') }
                        $match = $matches[0]
                        $cell.Formula = $formula.Substring(0, $match.Index) + $fix.replacement + $formula.Substring($match.Index + $match.Length)
                    }
                }
            }
            $writtenCells += Invoke-SheetPlan $sheet $task.plan ([string]$task.sheet) $notes
            if ($task.plainNote) { $sheet.Range([string]$task.plainNote).Font.ColorIndex = -4105 }
            if ($task.deleteRows) {
                $deleted = @($task.deleteRows | Sort-Object -Descending)
                $oldLast = $sheet.UsedRange.Row + $sheet.UsedRange.Rows.Count - 1
                $first = $deleted[-1]
                $delSpanRng = $sheet.Range(('A{0}:A{1}' -f $first, $oldLast)).EntireRow
                $delUniformH = $delSpanRng.RowHeight
                $delUniformHid = $delSpanRng.Hidden
                $needDelGeo = ($delUniformH -is [System.DBNull]) -or ($null -eq $delUniformH) -or ($delUniformHid -is [System.DBNull]) -or ($delUniformHid -eq $true)
                $keep = @()
                if ($needDelGeo) {
                    $keep = @(for ($r = $first; $r -le $oldLast; $r++) {
                        if ($r -notin $deleted) {
                            $row = $sheet.Range("A$r").EntireRow
                            @{ Height = $row.RowHeight; Hidden = $row.Hidden }
                        }
                    })
                }
                foreach ($r in $deleted) { $sheet.Range("A${r}:S${r}").Delete(-4162) | Out-Null }
                if ($needDelGeo) {
                    for ($i = 0; $i -lt $keep.Count; $i++) {
                        $row = $sheet.Range(('A{0}' -f ($first + $i))).EntireRow
                        if ($row.RowHeight -ne $keep[$i].Height) { $row.RowHeight = $keep[$i].Height }
                        if ($row.Hidden -ne $keep[$i].Hidden) { $row.Hidden = $keep[$i].Hidden }
                    }
                }
            }
            if ($task.sampleEnd) {
                $end = [int]$task.sampleEnd
                $number = $sheet.Range("B6:B$end")
                $number.WrapText = $false
                $number.ShrinkToFit = $true
                foreach ($column in @('D', 'E', 'R')) {
                    $text = $sheet.Range(('{0}6:{0}{1}' -f $column, $end))
                    $text.ShrinkToFit = $false
                    $text.WrapText = $true
                }
                $sheet.Range("A6:R$end").Rows.AutoFit() | Out-Null
            }
        }

        if ($job.show) {
            foreach ($name in $job.show) {
                $s = $book.Sheets.Item([string]$name)
                if ($s.Visible -eq 0) { $s.Visible = -1 }
            }
            if ($book.ActiveSheet.Name -notin $job.show) {
                $book.Sheets.Item([string]$job.show[0]).Activate()
            }
        } elseif ($job.hide) {
            $dirSheet = $null
            try { $dirSheet = $book.Worksheets.Item('目录') } catch { $dirSheet = $null }
            if ($dirSheet) { $dirSheet.Activate() }
        }
        if ($job.hide) {
            foreach ($name in $job.hide) {
                $s = $book.Sheets.Item([string]$name)
                if ($s.Visible -eq -1) { $s.Visible = 0 }
            }
        }

        $recalcOpt = $null
        if ($null -ne $job.PSObject.Properties['recalculate']) { $recalcOpt = $job.recalculate }
        # 在手动重算模式下执行且仅执行一次重算，避免恢复 Automatic 时触发二次全表重算
        if ($recalcOpt -eq 'rebuild') {
            $excel.CalculateFullRebuild()
        } elseif ($recalcOpt -eq 'full' -or $recalcOpt -eq $true) {
            $excel.CalculateFull()
        } else {
            $excel.Calculate()
        }
        $excel.Calculation = $origCalc
        $calcRestored = $true

        $audit = Get-WorkbookFormulaAudit $book
        $book.Save()

        if ($notes.Count -gt 0) {
            $book.Close($false)
            Release-ComRef $book
            $book = $null
            $book = $excel.Workbooks.Open($stagingPath, 0, $false)
            if ($book.ReadOnly) { throw 'Excel 以只读方式打开了待加批注的底稿。' }
            foreach ($note in $notes) {
                $cell = $book.Worksheets.Item($note.Sheet).Range($note.Address)
                if ($cell.Comment) { throw ('Excel 检查到目标格已有批注 ' + $note.Address + '。') }
                $comment = $cell.AddComment($note.Text)
                $comment.Shape.TextFrame.AutoSize = $true
            }
            $book.Save()
        }

        $book.Close($false)
        Release-ComRef $book
        $book = $null

        $outDir = [IO.Path]::GetDirectoryName($outFull)
        if ($outDir -and -not [IO.Directory]::Exists($outDir)) {
            [IO.Directory]::CreateDirectory($outDir) | Out-Null
        }
        [IO.File]::Copy($stagingPath, $outFull, $true)
        $sw.Stop()

        $ok = ($audit.errorCount -eq 0)
        $entry = [ordered]@{
            index        = $index
            templatePath = $tplFull
            outputPath   = $outFull
            ok           = $ok
            writtenCells = $writtenCells
            formulaCount = $audit.formulaCount
            errorCount   = $audit.errorCount
            errors       = $audit.errors
            elapsedMs    = [int]$sw.ElapsedMilliseconds
        }
        if (-not $ok) {
            $entry['error'] = ('发现 ' + $audit.errorCount + ' 个公式错误格。')
        }
        return [pscustomobject]$entry
    } finally {
        if ($book) {
            if ($calcSaved -and -not $calcRestored) {
                try { $excel.Calculation = $origCalc } catch {}
            }
            try { $book.Close($false) } catch {}
            Release-ComRef $book
            $book = $null
        }
        if ([IO.File]::Exists($stagingPath)) {
            try { [IO.File]::Delete($stagingPath) } catch {}
        }
    }
}

function Invoke-RecalcJob($excel, [string]$WorkbookPath, [string]$OutputPath) {
    $inFull = Resolve-FullPath $WorkbookPath
    if ([string]::IsNullOrWhiteSpace($inFull) -or -not [IO.File]::Exists($inFull)) {
        throw ('找不到输入工作簿 WorkbookPath：' + $WorkbookPath)
    }
    $targetFull = $inFull
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $targetFull = Resolve-FullPath $OutputPath
        $outDir = [IO.Path]::GetDirectoryName($targetFull)
        if ($outDir -and -not [IO.Directory]::Exists($outDir)) {
            [IO.Directory]::CreateDirectory($outDir) | Out-Null
        }
        if ($inFull -ine $targetFull) {
            [IO.File]::Copy($inFull, $targetFull, $true)
        }
    }
    $itemSw = [Diagnostics.Stopwatch]::StartNew()
    $recalcBook = $null
    try {
        $recalcBook = $excel.Workbooks.Open($targetFull, 0, $false)
        if ($recalcBook.ReadOnly) { throw ('Excel 以只读方式打开了工作簿：' + $targetFull) }
        $excel.CalculateFull()
        if ($SkipFormulaAudit) {
            $audit = [pscustomobject]@{ formulaCount = -1; errorCount = 0; errors = @() }
        } else {
            $audit = Get-WorkbookFormulaAudit $recalcBook
        }
        $recalcBook.Save()
        $recalcBook.Close($false)
        Release-ComRef $recalcBook
        $recalcBook = $null
        $itemSw.Stop()

        $ok = ($audit.errorCount -eq 0)
        return [pscustomobject][ordered]@{
            workbookPath = $inFull
            outputPath   = $targetFull
            ok           = $ok
            formulaCount = $audit.formulaCount
            errorCount   = $audit.errorCount
            errors       = $audit.errors
            elapsedMs    = [int]$itemSw.ElapsedMilliseconds
        }
    } finally {
        if ($recalcBook) {
            try { $recalcBook.Close($false) } catch {}
            Release-ComRef $recalcBook
            $recalcBook = $null
        }
    }
}

$totalSw = [Diagnostics.Stopwatch]::StartNew()
if (-not [Type]::GetTypeFromProgID('Excel.Application')) {
    throw '此电脑未安装桌面版 Microsoft Excel。'
}

$excel = $null
$results = [System.Collections.Generic.List[object]]::new()
$overallOk = $true

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.ScreenUpdating = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    try { $excel.AskToUpdateLinks = $false } catch {}
    try { $excel.PrintCommunication = $false } catch {}
    $excel.AutomationSecurity = 3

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
                $recRes = Invoke-RecalcJob $excel $wp $op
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
        $recRes = Invoke-RecalcJob $excel $WorkbookPath $OutputPath
        if (-not $recRes.ok) { $overallOk = $false }
        $results.Add($recRes)
    }
} finally {
    if ($excel) {
        try { $excel.PrintCommunication = $true } catch {}
        try { $excel.Quit() } catch {}
        Release-ComRef $excel
        $excel = $null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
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
