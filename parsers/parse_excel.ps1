# 一関営業所管轄 時刻表 Excel ネイティブ解析スクリプト (parsers/parse_excel.ps1)
# Python不要: Windows PowerShell 5.1 + .NET で .xlsx / .xlsm を高速解析 (.xls は Excel COM フォールバック)
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [string]$OutDir = "",

    [switch]$Inspect = $true,

    [switch]$IncludeHiddenSheets = $false
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ProjectRoot = Split-Path -Parent $ScriptDir
if ([string]::IsNullOrWhiteSpace($OutDir)) {
    $OutDir = Join-Path $ProjectRoot "output\parsed"
}
if (-not (Test-Path -LiteralPath $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}

function Normalize-Inline([string]$Text) {
    if ($null -eq $Text) { return "" }
    $norm = $Text.Normalize([System.Text.NormalizationForm]::FormKC)
    $norm = $norm -replace "[\r\n\t\u3000]+", " "
    $norm = $norm -replace " {2,}", " "
    return $norm.Trim()
}

function Convert-ColLettersToIndex([string]$Letters) {
    $sum = 0
    foreach ($ch in $Letters.ToUpperInvariant().ToCharArray()) {
        $sum = $sum * 26 + ([int]$ch - [int][char]'A' + 1)
    }
    return $sum - 1 # 0-based
}

function Parse-CellRef([string]$Ref) {
    if ($Ref -match '^([A-Za-z]+)(\d+)$') {
        return @{
            Col = (Convert-ColLettersToIndex $Matches[1])
            Row = ([int]$Matches[2] - 1)
        }
    }
    return $null
}

function Convert-ExcelSerialToTime([double]$Serial) {
    if ($Serial -lt 0 -or $Serial -ge 1.25) { return $null }
    $totalMinutes = [int][Math]::Round($Serial * 24.0 * 60.0)
    $h = [int][Math]::Floor($totalMinutes / 60)
    $m = $totalMinutes % 60
    if ($h -ge 0 -and $h -le 29 -and $m -ge 0 -and $m -le 59) {
        return ("{0:D2}:{1:D2}" -f $h, $m)
    }
    return $null
}

function Parse-TimeCell([string]$Text) {
    $raw = Normalize-Inline $Text
    if ([string]::IsNullOrEmpty($raw)) {
        return @{ raw = ""; is_time = $false; time = $null; minutes = $null; is_pass = $false }
    }
    if ($raw -match '^[↓↑レﾚ―—－\-＝=｜|・…]+$') {
        return @{ raw = $raw; is_time = $false; time = $null; minutes = $null; is_pass = $true }
    }
    if ($raw -match '(?<!\d)(\d{1,2})\s*[:：]\s*(\d{2})(?!\d)' -or $raw -match '(?<!\d)(\d{1,2})\s*時\s*(\d{1,2})\s*分?') {
        $h = [int]$Matches[1]
        $m = [int]$Matches[2]
        if ($h -ge 0 -and $h -le 29 -and $m -ge 0 -and $m -le 59) {
            return @{
                raw     = $raw
                is_time = $true
                time    = ("{0:D2}:{1:D2}" -f $h, $m)
                minutes = ($h * 60 + $m)
                is_pass = $false
            }
        }
    }
    return @{ raw = $raw; is_time = $false; time = $null; minutes = $null; is_pass = $false }
}

function Analyze-TableGrid([object[]]$Rows) {
    $rowCount = $Rows.Count
    $colCount = 0
    foreach ($r in $Rows) {
        if ($r.Count -gt $colCount) { $colCount = $r.Count }
    }

    $timeCells = New-Object System.Collections.ArrayList
    $passCount = 0
    $nonEmpty = 0
    $rowTimeCounts = New-Object int[] $rowCount
    $colTimeCounts = New-Object int[] $colCount
    $hourColHits = 0

    for ($rIdx = 0; $rIdx -lt $rowCount; $rIdx++) {
        $row = $Rows[$rIdx]
        for ($cIdx = 0; $cIdx -lt $row.Count; $cIdx++) {
            $txt = Normalize-Inline $row[$cIdx]
            if ([string]::IsNullOrEmpty($txt)) { continue }
            $nonEmpty++
            $p = Parse-TimeCell $txt
            if ($p.is_time) {
                [void]$timeCells.Add([PSCustomObject]@{
                    row     = $rIdx
                    col     = $cIdx
                    time    = $p.time
                    minutes = $p.minutes
                    raw     = $p.raw
                })
                $rowTimeCounts[$rIdx]++
                $colTimeCounts[$cIdx]++
            } elseif ($p.is_pass) {
                $passCount++
            }
            if ($cIdx -eq 0 -and $txt -match '^([5-9]|1[0-9]|2[0-4])時?$') {
                $hourColHits++
            }
        }
        # 一関営業所バス停時刻表特有の3セル分割形式 ([時] [:] [分]) を検出
        for ($cIdx = 0; $cIdx -lt ($row.Count - 2); $cIdx++) {
            $cH = Normalize-Inline $row[$cIdx]
            $cSep = Normalize-Inline $row[$cIdx + 1]
            $cM = Normalize-Inline $row[$cIdx + 2]
            if (($cSep -eq ':' -or $cSep -eq '：') -and $cH -match '^\d{1,2}$' -and $cM -match '^\d{1,2}$') {
                $h = [int]$cH
                $m = [int]$cM
                if ($h -ge 0 -and $h -le 29 -and $m -ge 0 -and $m -le 59) {
                    [void]$timeCells.Add([PSCustomObject]@{
                        row     = $rIdx
                        col     = $cIdx
                        time    = ("{0:D2}:{1:D2}" -f $h, $m)
                        minutes = ($h * 60 + $m)
                        raw     = "$cH`:$cM"
                        split   = $true
                    })
                    $rowTimeCounts[$rIdx]++
                    $colTimeCounts[$cIdx]++
                }
            }
        }
    }

    $splitCount = @($timeCells | Where-Object { $_.PSObject.Properties['split'] -and $_.split }).Count
    $layoutGuess = "unknown"
    if ($splitCount -ge 2) {
        $layoutGuess = "bus_stop_split_colon"
    } elseif ($timeCells.Count -ge 3) {
        $activeRows = @($rowTimeCounts | Where-Object { $_ -ge 2 }).Count
        $activeCols = @($colTimeCounts | Where-Object { $_ -ge 2 }).Count
        if ($activeRows -ge 2 -and $activeCols -ge 2) {
            $layoutGuess = "matrix"
        } elseif ($activeCols -eq 1 -and $activeRows -ge 3) {
            $layoutGuess = "list"
        } else {
            $layoutGuess = "tabular_times"
        }
    } elseif ($hourColHits -ge 4) {
        $layoutGuess = "station_clock"
    }

    $stopColCandidates = @()
    if ($layoutGuess -eq "matrix" -and $timeCells.Count -gt 0) {
        $firstTimeCol = ($timeCells | Measure-Object -Property col -Minimum).Minimum
        $limitCol = [Math]::Max(1, [int]$firstTimeCol)
        for ($c = 0; $c -lt $limitCol; $c++) {
            $hits = 0
            for ($r = 0; $r -lt $rowCount; $r++) {
                if ($c -lt $Rows[$r].Count -and $rowTimeCounts[$r] -gt 0) {
                    $val = Normalize-Inline $Rows[$r][$c]
                    if (-not [string]::IsNullOrEmpty($val) -and -not (Parse-TimeCell $val).is_time) {
                        $hits++
                    }
                }
            }
            if ($hits -ge 2) { $stopColCandidates += $c }
        }
    }

    $warnings = @()
    if ($layoutGuess -eq "matrix") {
        $byCol = @{}
        foreach ($tc in $timeCells) {
            $key = [int]$tc.col
            if (-not $byCol.ContainsKey($key)) { $byCol[$key] = New-Object System.Collections.ArrayList }
            [void]$byCol[$key].Add($tc)
        }
        foreach ($cKey in ($byCol.Keys | Sort-Object)) {
            $items = @($byCol[$cKey] | Sort-Object -Property row)
            for ($i = 1; $i -lt $items.Count; $i++) {
                $prev = $items[$i - 1]
                $cur = $items[$i]
                if ($cur.minutes -lt $prev.minutes -and ($prev.minutes - $cur.minutes) -lt 720) {
                    $warnings += "列$($cKey + 1): 行$($prev.row + 1)($($prev.time)) -> 行$($cur.row + 1)($($cur.time)) で時刻逆転の可能性"
                }
            }
        }
    }

    $timeRows = @()
    for ($i = 0; $i -lt $rowCount; $i++) { if ($rowTimeCounts[$i] -gt 0) { $timeRows += $i } }
    $timeCols = @()
    for ($i = 0; $i -lt $colCount; $i++) { if ($colTimeCounts[$i] -gt 0) { $timeCols += $i } }

    return [ordered]@{
        row_count           = $rowCount
        col_count           = $colCount
        non_empty_cells     = $nonEmpty
        time_cell_count     = $timeCells.Count
        pass_cell_count     = $passCount
        layout_guess        = $layoutGuess
        stop_col_candidates = $stopColCandidates
        time_rows           = $timeRows
        time_cols           = $timeCols
        warnings            = $warnings
    }
}

function Split-IntoTableBlocks([object[]]$Grid) {
    $blocks = New-Object System.Collections.ArrayList
    $curRows = New-Object System.Collections.ArrayList
    $curStart = 0

    for ($rIdx = 0; $rIdx -lt $Grid.Count; $rIdx++) {
        $row = $Grid[$rIdx]
        $hasData = $false
        foreach ($cell in $row) {
            if (-not [string]::IsNullOrEmpty($cell)) { $hasData = $true; break }
        }
        if ($hasData) {
            if ($curRows.Count -eq 0) { $curStart = $rIdx }
            [void]$curRows.Add($row)
        } else {
            if ($curRows.Count -gt 0) {
                [void]$blocks.Add(@{ start = $curStart; rows = @($curRows) })
                $curRows = New-Object System.Collections.ArrayList
            }
        }
    }
    if ($curRows.Count -gt 0) {
        [void]$blocks.Add(@{ start = $curStart; rows = @($curRows) })
    }

    $trimmedBlocks = New-Object System.Collections.ArrayList
    foreach ($blk in $blocks) {
        $maxCol = 0
        foreach ($r in $blk.rows) {
            for ($c = $r.Count - 1; $c -ge 0; $c--) {
                if (-not [string]::IsNullOrEmpty($r[$c])) {
                    if (($c + 1) -gt $maxCol) { $maxCol = $c + 1 }
                    break
                }
            }
        }
        if ($maxCol -gt 0) {
            $trimmedRows = New-Object System.Collections.ArrayList
            foreach ($r in $blk.rows) {
                $slice = New-Object string[] $maxCol
                for ($c = 0; $c -lt $maxCol; $c++) {
                    $slice[$c] = if ($c -lt $r.Count) { $r[$c] } else { "" }
                }
                [void]$trimmedRows.Add($slice)
            }
            [void]$trimmedBlocks.Add(@{ start = $blk.start; rows = @($trimmedRows) })
        }
    }
    return @($trimmedBlocks)
}

function Read-ZipEntryXml([System.IO.Compression.ZipArchive]$Zip, [string]$EntryPath) {
    $cleanPath = $EntryPath.TrimStart('/') -replace '\\', '/'
    $entry = $Zip.GetEntry($cleanPath)
    if ($null -eq $entry) { return $null }
    $stream = $entry.Open()
    try {
        $xml = New-Object System.Xml.XmlDocument
        $xml.PreserveWhitespace = $true
        $xml.Load($stream)
        return $xml
    } finally {
        $stream.Dispose()
    }
}

function Parse-XlsxNative([string]$FilePath) {
    $zip = [System.IO.Compression.ZipFile]::OpenRead($FilePath)
    try {
        # 1. Shared Strings
        $sharedStrings = @()
        $ssXml = Read-ZipEntryXml $zip "xl/sharedStrings.xml"
        if ($null -ne $ssXml) {
            $nsm = New-Object System.Xml.XmlNamespaceManager($ssXml.NameTable)
            $nsm.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            $siNodes = $ssXml.SelectNodes("//x:si", $nsm)
            $ssList = New-Object System.Collections.ArrayList
            foreach ($si in $siNodes) {
                $tNodes = $si.SelectNodes("x:t | x:r/x:t", $nsm)
                $sb = New-Object System.Text.StringBuilder
                foreach ($t in $tNodes) { [void]$sb.Append($t.InnerText) }
                [void]$ssList.Add($sb.ToString())
            }
            $sharedStrings = @($ssList)
        }

        # 2. Styles (時刻フォーマット判定)
        $timeStyleIndices = New-Object 'System.Collections.Generic.HashSet[int]'
        $stylesXml = Read-ZipEntryXml $zip "xl/styles.xml"
        if ($null -ne $stylesXml) {
            $nsm = New-Object System.Xml.XmlNamespaceManager($stylesXml.NameTable)
            $nsm.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            $customNumFmts = @{}
            foreach ($nf in $stylesXml.SelectNodes("//x:numFmts/x:numFmt", $nsm)) {
                $customNumFmts[[int]$nf.GetAttribute("numFmtId")] = $nf.GetAttribute("formatCode")
            }
            $builtinTimeIds = @(18, 19, 20, 21, 45, 46, 47)
            $xfNodes = $stylesXml.SelectNodes("//x:cellXfs/x:xf", $nsm)
            for ($i = 0; $i -lt $xfNodes.Count; $i++) {
                $fmtIdStr = $xfNodes[$i].GetAttribute("numFmtId")
                if ([string]::IsNullOrEmpty($fmtIdStr)) { continue }
                $fmtId = [int]$fmtIdStr
                $isTimeFmt = $builtinTimeIds -contains $fmtId
                if (-not $isTimeFmt -and $customNumFmts.ContainsKey($fmtId)) {
                    $code = $customNumFmts[$fmtId].ToLowerInvariant()
                    if ($code -match 'h' -and $code -match 'm') { $isTimeFmt = $true }
                }
                if ($isTimeFmt) { [void]$timeStyleIndices.Add($i) }
            }
        }

        # 3. Workbook & Rels
        $wbXml = Read-ZipEntryXml $zip "xl/workbook.xml"
        $relsXml = Read-ZipEntryXml $zip "xl/_rels/workbook.xml.rels"
        $relMap = @{}
        foreach ($rel in $relsXml.DocumentElement.ChildNodes) {
            if ($rel.LocalName -eq "Relationship") {
                $relMap[$rel.GetAttribute("Id")] = $rel.GetAttribute("Target")
            }
        }

        $wbNsm = New-Object System.Xml.XmlNamespaceManager($wbXml.NameTable)
        $wbNsm.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
        $wbNsm.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

        $units = New-Object System.Collections.ArrayList
        $sheetNodes = $wbXml.SelectNodes("//x:sheets/x:sheet", $wbNsm)
        $sheetIndex = 0

        foreach ($sh in $sheetNodes) {
            $sheetIndex++
            $shName = $sh.GetAttribute("name")
            $state = $sh.GetAttribute("state")
            $isVisible = [string]::IsNullOrEmpty($state) -or $state -eq "visible"
            if (-not $IncludeHiddenSheets -and -not $isVisible) { continue }

            $rId = $sh.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            $target = $relMap[$rId]
            if (-not $target.StartsWith("xl/")) { $target = "xl/" + $target.TrimStart('/') }

            $shXml = Read-ZipEntryXml $zip $target
            if ($null -eq $shXml) { continue }

            $shNsm = New-Object System.Xml.XmlNamespaceManager($shXml.NameTable)
            $shNsm.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

            $cellMap = @{}
            $maxRow = 0
            $maxCol = 0

            foreach ($cNode in $shXml.SelectNodes("//x:sheetData/x:row/x:c", $shNsm)) {
                $ref = $cNode.GetAttribute("r")
                $pos = Parse-CellRef $ref
                if ($null -eq $pos) { continue }
                $r0 = $pos.Row
                $c0 = $pos.Col
                if (($r0 + 1) -gt $maxRow) { $maxRow = $r0 + 1 }
                if (($c0 + 1) -gt $maxCol) { $maxCol = $c0 + 1 }

                $cellType = $cNode.GetAttribute("t")
                $styleAttr = $cNode.GetAttribute("s")
                $isTimeStyle = $false
                if (-not [string]::IsNullOrEmpty($styleAttr)) {
                    $isTimeStyle = $timeStyleIndices.Contains([int]$styleAttr)
                }

                $valStr = ""
                if ($cellType -eq "s") {
                    $vNode = $cNode.SelectSingleNode("x:v", $shNsm)
                    if ($null -ne $vNode) {
                        $sIdx = [int]$vNode.InnerText
                        if ($sIdx -ge 0 -and $sIdx -lt $sharedStrings.Count) {
                            $valStr = $sharedStrings[$sIdx]
                        }
                    }
                } elseif ($cellType -eq "inlineStr") {
                    $tNodes = $cNode.SelectNodes(".//x:t", $shNsm)
                    $sb = New-Object System.Text.StringBuilder
                    foreach ($t in $tNodes) { [void]$sb.Append($t.InnerText) }
                    $valStr = $sb.ToString()
                } elseif ($cellType -eq "str" -or $cellType -eq "b" -or $cellType -eq "e") {
                    $vNode = $cNode.SelectSingleNode("x:v", $shNsm)
                    if ($null -ne $vNode) { $valStr = $vNode.InnerText }
                } else {
                    $vNode = $cNode.SelectSingleNode("x:v", $shNsm)
                    if ($null -ne $vNode) {
                        $rawNum = $vNode.InnerText
                        $numVal = 0.0
                        if ([double]::TryParse($rawNum, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$numVal)) {
                            if ($isTimeStyle) {
                                $tStr = Convert-ExcelSerialToTime $numVal
                                $valStr = if ($null -ne $tStr) { $tStr } else { $rawNum }
                            } elseif ([Math]::Abs($numVal - [Math]::Round($numVal)) -lt 1e-9) {
                                $valStr = [string][long][Math]::Round($numVal)
                            } else {
                                $valStr = $rawNum
                            }
                        } else {
                            $valStr = $rawNum
                        }
                    }
                }

                $cellMap["$r0,$c0"] = Normalize-Inline $valStr
            }

            # 結合セルの展開
            $mergedRanges = @()
            foreach ($mc in $shXml.SelectNodes("//x:mergeCells/x:mergeCell", $shNsm)) {
                $rngStr = $mc.GetAttribute("ref")
                $mergedRanges += $rngStr
                $parts = $rngStr -split ':'
                if ($parts.Count -eq 2) {
                    $p1 = Parse-CellRef $parts[0]
                    $p2 = Parse-CellRef $parts[1]
                    if ($null -ne $p1 -and $null -ne $p2) {
                        $topVal = if ($cellMap.ContainsKey("$($p1.Row),$($p1.Col)")) { $cellMap["$($p1.Row),$($p1.Col)"] } else { "" }
                        for ($rr = $p1.Row; $rr -le $p2.Row; $rr++) {
                            for ($cc = $p1.Col; $cc -le $p2.Col; $cc++) {
                                $cellMap["$rr,$cc"] = $topVal
                            }
                        }
                    }
                }
            }

            # 2次元グリッド構築
            $grid = New-Object System.Collections.ArrayList
            for ($rr = 0; $rr -lt $maxRow; $rr++) {
                $rowArr = New-Object string[] $maxCol
                for ($cc = 0; $cc -lt $maxCol; $cc++) {
                    $key = "$rr,$cc"
                    $rowArr[$cc] = if ($cellMap.ContainsKey($key)) { $cellMap[$key] } else { "" }
                }
                [void]$grid.Add($rowArr)
            }

            $blocks = Split-IntoTableBlocks @($grid)
            $tables = New-Object System.Collections.ArrayList
            $tIdx = 0
            foreach ($blk in $blocks) {
                [void]$tables.Add([ordered]@{
                    table_index      = $tIdx
                    start_row_1based = ($blk.start + 1)
                    rows             = $blk.rows
                    analysis         = (Analyze-TableGrid $blk.rows)
                })
                $tIdx++
            }

            [void]$units.Add([ordered]@{
                unit_type     = "excel_sheet"
                index         = $sheetIndex
                name          = $shName
                visible       = $isVisible
                max_row       = $maxRow
                max_col       = $maxCol
                merged_ranges = $mergedRanges
                tables        = @($tables)
            })
        }

        return [ordered]@{
            schema_version = "1.0"
            meta           = [ordered]@{
                source_type = "excel"
                source_path = (Resolve-Path -LiteralPath $FilePath).Path
                file_name   = (Split-Path -Leaf $FilePath)
                parsed_at   = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
                parser      = "powershell/openxml-native"
                sheet_count = $units.Count
            }
            units          = @($units)
        }
    } finally {
        $zip.Dispose()
    }
}

function Parse-XlsCom([string]$FilePath) {
    $excel = $null
    $wb = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open((Resolve-Path -LiteralPath $FilePath).Path, $null, $true)
        $units = New-Object System.Collections.ArrayList

        for ($i = 1; $i -le $wb.Worksheets.Count; $i++) {
            $ws = $wb.Worksheets.Item($i)
            $isVisible = ($ws.Visible -eq -1)
            if (-not $IncludeHiddenSheets -and -not $isVisible) { continue }

            $used = $ws.UsedRange
            $maxRow = $used.Rows.Count
            $maxCol = $used.Columns.Count
            $grid = New-Object System.Collections.ArrayList

            for ($r = 1; $r -le $maxRow; $r++) {
                $rowArr = New-Object string[] $maxCol
                for ($c = 1; $c -le $maxCol; $c++) {
                    $cell = $used.Cells.Item($r, $c)
                    $rowArr[$c - 1] = Normalize-Inline ([string]$cell.Text)
                }
                [void]$grid.Add($rowArr)
            }

            $blocks = Split-IntoTableBlocks @($grid)
            $tables = New-Object System.Collections.ArrayList
            $tIdx = 0
            foreach ($blk in $blocks) {
                [void]$tables.Add([ordered]@{
                    table_index      = $tIdx
                    start_row_1based = ($blk.start + 1)
                    rows             = $blk.rows
                    analysis         = (Analyze-TableGrid $blk.rows)
                })
                $tIdx++
            }

            [void]$units.Add([ordered]@{
                unit_type     = "excel_sheet"
                index         = $i
                name          = $ws.Name
                visible       = $isVisible
                max_row       = $maxRow
                max_col       = $maxCol
                merged_ranges = @()
                tables        = @($tables)
            })
        }

        return [ordered]@{
            schema_version = "1.0"
            meta           = [ordered]@{
                source_type = "excel"
                source_path = (Resolve-Path -LiteralPath $FilePath).Path
                file_name   = (Split-Path -Leaf $FilePath)
                parsed_at   = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
                parser      = "powershell/excel-com"
                sheet_count = $units.Count
            }
            units          = @($units)
        }
    } finally {
        if ($null -ne $wb) { $wb.Close($false) | Out-Null }
        if ($null -ne $excel) {
            $excel.Quit()
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        }
    }
}

function Build-InspectionMarkdown($Result) {
    $lines = New-Object System.Collections.ArrayList
    [void]$lines.Add("# 構造診断レポート: $($Result.meta.file_name)")
    [void]$lines.Add("")
    [void]$lines.Add("- **ファイル種別**: ``$($Result.meta.source_type)``")
    [void]$lines.Add("- **元パス**: ``$($Result.meta.source_path)``")
    [void]$lines.Add("- **解析日時**: ``$($Result.meta.parsed_at)``")
    [void]$lines.Add("- **パーサー**: ``$($Result.meta.parser)``")
    [void]$lines.Add("")
    [void]$lines.Add("## シート一覧（全 $($Result.units.Count) 件）")
    [void]$lines.Add("")

    $idx = 0
    foreach ($u in $Result.units) {
        $idx++
        [void]$lines.Add("### $idx. $($u.name)")
        [void]$lines.Add("- サイズ: ``$($u.max_row)行 × $($u.max_col)列`` / 表示: ``$($u.visible)``")
        if ($u.merged_ranges.Count -gt 0) {
            $preview = ($u.merged_ranges | Select-Object -First 12) -join ", "
            [void]$lines.Add("- 結合セル ($($u.merged_ranges.Count) 件): ``$preview``")
        }
        [void]$lines.Add("- 検出テーブル数: ``$($u.tables.Count)``")
        $tIdx = 0
        foreach ($tbl in $u.tables) {
            $tIdx++
            $st = $tbl.analysis
            [void]$lines.Add("  - **Table $tIdx** (開始行 $($tbl.start_row_1based)): ``$($st.row_count)行 × $($st.col_count)列`` / 時刻セル ``$($st.time_cell_count)`` / 通過記号 ``$($st.pass_cell_count)`` / 推定レイアウト ``$($st.layout_guess)``")
            foreach ($w in $st.warnings) {
                [void]$lines.Add("    - ⚠ $w")
            }
            $previewRows = @($tbl.rows | Select-Object -First 5)
            if ($previewRows.Count -gt 0) {
                $maxC = [Math]::Min(10, $st.col_count)
                [void]$lines.Add("")
                $hdr = "| " + ((1..$maxC | ForEach-Object { "C$_" }) -join " | ") + " |"
                $sep = "| " + ((1..$maxC | ForEach-Object { "---" }) -join " | ") + " |"
                [void]$lines.Add($hdr)
                [void]$lines.Add($sep)
                foreach ($r in $previewRows) {
                    $cells = for ($c = 0; $c -lt $maxC; $c++) {
                        $v = if ($c -lt $r.Count) { $r[$c] } else { "" }
                        $v = $v -replace '\|', '\|'
                        if ($v.Length -gt 24) { $v.Substring(0, 24) } else { $v }
                    }
                    [void]$lines.Add("| " + ($cells -join " | ") + " |")
                }
                [void]$lines.Add("")
            }
        }
    }
    return ($lines -join "`n")
}

# メイン処理
$resolvedInput = (Resolve-Path -LiteralPath $InputPath).Path
$targets = @()
if (Test-Path -LiteralPath $resolvedInput -PathType Leaf) {
    $targets = @(Get-Item -LiteralPath $resolvedInput)
} else {
    $targets = @(Get-ChildItem -LiteralPath $resolvedInput -Recurse -File | Where-Object {
        $_.Extension.ToLowerInvariant() -in @(".xlsx", ".xlsm", ".xls") -and -not $_.Name.StartsWith("~$")
    })
}

if ($targets.Count -eq 0) {
    Write-Warning "解析対象の Excel ファイルが見つかりませんでした: $resolvedInput"
    exit 0
}

$okCount = 0
$errList = New-Object System.Collections.ArrayList

foreach ($file in $targets) {
    Write-Host "[PARSE] $($file.Name) ..."
    try {
        $ext = $file.Extension.ToLowerInvariant()
        $res = if ($ext -in @(".xlsx", ".xlsm")) {
            Parse-XlsxNative $file.FullName
        } else {
            Parse-XlsCom $file.FullName
        }

        $jsonPath = Join-Path $OutDir "$($file.BaseName).parsed.json"
        $jsonText = $res | ConvertTo-Json -Depth 12
        [System.IO.File]::WriteAllText($jsonPath, $jsonText, (New-Object System.Text.UTF8Encoding($false)))

        if ($Inspect) {
            $mdPath = Join-Path $OutDir "$($file.BaseName).inspect.md"
            $mdText = Build-InspectionMarkdown $res
            [System.IO.File]::WriteAllText($mdPath, $mdText, (New-Object System.Text.UTF8Encoding($false)))
        }
        $okCount++
    } catch {
        $msg = $_.Exception.Message
        Write-Warning "  [ERROR] $($file.Name): $msg"
        [void]$errList.Add([PSCustomObject]@{ file = $file.Name; error = $msg })
    }
}

if ($errList.Count -gt 0) {
    $errPath = Join-Path $OutDir "_parse_errors.json"
    [System.IO.File]::WriteAllText($errPath, ($errList | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false)))
}

Write-Host "完了: 成功 $okCount 件 / エラー $($errList.Count) 件（全 $($targets.Count) 件）"
