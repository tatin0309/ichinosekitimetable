# 一関営業所管内 時刻表マスターデータ生成スクリプト (tools/build_master.ps1)
# DiaDesk の時刻表データ + 料金表PDF解析データ(fares.json) を統合し、
# 時刻表PDFに抜けがあるバス停（一関営業所・一関駅線の途中停、中田団地線の雇用促進住宅前、平泉循環線等）を自動補完する。
param(
    [string]$TimetableJson = "S:\src\projects\DiaDesk\data\timetable.json",
    [string]$FaresJson     = "S:\src\projects\DiaDesk\data\fares.json",
    [string]$OutJson       = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ProjectRoot = Split-Path -Parent $ScriptDir
if ([string]::IsNullOrWhiteSpace($OutJson)) {
    $OutJson = Join-Path $ProjectRoot "data\master_timetable.json"
}

$outDir = Split-Path -Parent $OutJson
if (-not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

function Convert-ToMin([string]$hhmm) {
    if ([string]::IsNullOrWhiteSpace($hhmm) -or $hhmm -notmatch '^(\d{1,2}):(\d{2})$') { return $null }
    return ([int]$Matches[1] * 60 + [int]$Matches[2])
}

function Convert-FromMin([int]$totalMin) {
    $h = [int][Math]::Floor($totalMin / 60) % 24
    $m = $totalMin % 60
    return ("{0:D2}:{1:D2}" -f $h, $m)
}

function Get-ZonePosition($zVal) {
    if ($zVal -is [System.Array] -and $zVal.Count -ge 2) {
        return ([double]$zVal[0] + [double]$zVal[1]) / 2.0
    }
    return [double]$zVal
}

# 1. 元データ読み込み
$tt = Get-Content -Raw -Encoding UTF8 $TimetableJson | ConvertFrom-Json
$fd = Get-Content -Raw -Encoding UTF8 $FaresJson | ConvertFrom-Json

# 2. 停留所マスター構築（時刻表ベース + 料金表PDF補完）
$stopById = @{}
$stopIdByName = @{}
$stopsList = New-Object System.Collections.ArrayList

foreach ($s in $tt.stops) {
    $entry = [PSCustomObject]@{
        id           = $s.id
        name         = $s.name
        kana         = $s.kana
        is_hub       = [bool]$s.is_hub
        source       = "timetable_pdf"
        complemented = $false
    }
    $stopById[$s.id] = $entry
    $stopIdByName[$s.name] = $s.id
    [void]$stopsList.Add($entry)
}

# 料金表PDF表記ゆれエイリアス
$fareAlias = @{
    "祥雲寺前" = "祥雲寺"
    "願成寺前" = "願成寺"
}

$complementedStops = New-Object System.Collections.ArrayList
$complementedTripCount = 0

foreach ($tbl in $fd.tables) {
    if (-not $tbl.stop_to_zone) { continue }
    foreach ($prop in $tbl.stop_to_zone.PSObject.Properties) {
        $sname = $prop.Name
        if ($stopIdByName.ContainsKey($sname)) { continue }
        $aliasTarget = if ($fareAlias.ContainsKey($sname)) { $fareAlias[$sname] } else { $null }
        if ($aliasTarget -and $stopIdByName.ContainsKey($aliasTarget)) {
            # 既存停留所の別名として紐付け（重複登録しない）
            $stopIdByName[$sname] = $stopIdByName[$aliasTarget]
            continue
        }
        # 新規補完停留所として追加
        $md5 = [System.Security.Cryptography.MD5]::Create()
        $hashBytes = $md5.ComputeHash([System.Text.Encoding]::UTF8.GetBytes("fare:$sname"))
        $hex = ([BitConverter]::ToString($hashBytes) -replace '-', '').ToLower().Substring(0, 8)
        $newId = "fare_$hex"
        $newStop = [PSCustomObject]@{
            id           = $newId
            name         = $sname
            kana         = ""
            is_hub       = $false
            source       = "fare_table_pdf"
            fare_route   = $tbl.name
            complemented = $true
        }
        $stopById[$newId] = $newStop
        $stopIdByName[$sname] = $newId
        [void]$stopsList.Add($newStop)
        [void]$complementedStops.Add([PSCustomObject]@{
            id    = $newId
            name  = $sname
            route = $tbl.name
        })
    }
}

# 3. ルートマップ作成
$routeMap = @{}
foreach ($r in $tt.routes) { $routeMap[$r.route_id] = $r }

# 4. 料金表PDFから「路線ごとの順序付き停留所リスト（区界位置付き）」を作成
$fareTableByRoute = @{}
foreach ($tbl in $fd.tables) {
    if (-not $tbl.stop_to_zone) { continue }
    $ordered = New-Object System.Collections.ArrayList
    $idx = 0
    foreach ($prop in $tbl.stop_to_zone.PSObject.Properties) {
        $sname = $prop.Name
        $sid = $stopIdByName[$sname]
        $pos = Get-ZonePosition $prop.Value
        [void]$ordered.Add([PSCustomObject]@{
            stop_id = $sid
            name    = $sname
            pos     = $pos
            order   = $idx
        })
        $idx++
    }
    $fareTableByRoute[$tbl.id] = [PSCustomObject]@{
        table   = $tbl
        ordered = @($ordered)
    }
}

# 5. 各便の抜け途中停留所を料金表の区界・キロ程比で自動按分補完
$outTrips = New-Object System.Collections.ArrayList

foreach ($trip in $tt.trips) {
    $r = $routeMap[$trip.route_id]
    $rName = if ($r) { [string]$r.route_name } else { "" }

    # 該当する料金表を検索
    $matchedFare = $null
    foreach ($kv in $fareTableByRoute.GetEnumerator()) {
        foreach ($m in $kv.Value.table.route_match) {
            if ($rName -eq $m -or $rName -like "*$m*") {
                $matchedFare = $kv.Value
                break
            }
        }
        if ($matchedFare) { break }
    }

    $origSt = @($trip.stop_times)
    $newSt = New-Object System.Collections.ArrayList

    if ($matchedFare -and $origSt.Count -ge 2) {
        # 料金表の停留所マップ（stop_id -> pos, order）
        $fMap = @{}
        foreach ($fs in $matchedFare.ordered) {
            if (-not $fMap.ContainsKey($fs.stop_id)) {
                $fMap[$fs.stop_id] = $fs
            }
        }

        $tripHadComplement = $false
        for ($i = 0; $i -lt $origSt.Count; $i++) {
            $cur = $origSt[$i]
            [void]$newSt.Add([PSCustomObject]@{
                stop_id      = $cur.stop_id
                arrival      = $cur.arrival
                departure    = $cur.departure
                platform     = $cur.platform
                estimated    = $false
                complemented = $false
            })

            if ($i -lt ($origSt.Count - 1)) {
                $nxt = $origSt[$i + 1]
                if ($fMap.ContainsKey($cur.stop_id) -and $fMap.ContainsKey($nxt.stop_id)) {
                    $fCur = $fMap[$cur.stop_id]
                    $fNxt = $fMap[$nxt.stop_id]
                    $o1 = $fCur.order
                    $o2 = $fNxt.order
                    $t1 = Convert-ToMin $(if ($cur.departure) { $cur.departure } else { $cur.arrival })
                    $t2 = Convert-ToMin $(if ($nxt.arrival) { $nxt.arrival } else { $nxt.departure })

                    if ($null -ne $t1 -and $null -ne $t2 -and $t2 -ge $t1 -and [Math]::Abs($o2 - $o1) -gt 1) {
                        $step = if ($o2 -gt $o1) { 1 } else { -1 }
                        $p1 = $fCur.pos
                        $p2 = $fNxt.pos
                        $pSpan = [Math]::Abs($p2 - $p1)

                        # 既にこの便に含まれている停留所IDは二重挿入しない
                        $existingInTrip = @{}
                        foreach ($x in $origSt) { $existingInTrip[$x.stop_id] = $true }

                        for ($k = $o1 + $step; $k -ne $o2; $k += $step) {
                            $mid = $matchedFare.ordered[$k]
                            if ($existingInTrip.ContainsKey($mid.stop_id)) { continue }
                            $ratio = if ($pSpan -gt 0.0001) {
                                [Math]::Abs($mid.pos - $p1) / $pSpan
                            } else {
                                [Math]::Abs($k - $o1) / [double][Math]::Abs($o2 - $o1)
                            }
                            $estMin = [int][Math]::Round($t1 + ($t2 - $t1) * $ratio)
                            $estStr = Convert-FromMin $estMin
                            [void]$newSt.Add([PSCustomObject]@{
                                stop_id      = $mid.stop_id
                                arrival      = $estStr
                                departure    = $estStr
                                platform     = ""
                                estimated    = $true
                                complemented = $true
                            })
                            $tripHadComplement = $true
                        }
                    }
                }
            }
        }
        if ($tripHadComplement) { $complementedTripCount++ }
    } else {
        foreach ($cur in $origSt) {
            [void]$newSt.Add([PSCustomObject]@{
                stop_id      = $cur.stop_id
                arrival      = $cur.arrival
                departure    = $cur.departure
                platform     = $cur.platform
                estimated    = $false
                complemented = $false
            })
        }
    }

    [void]$outTrips.Add([PSCustomObject]@{
        trip_id       = $trip.trip_id
        route_id      = $trip.route_id
        calendar      = $trip.calendar
        exclude_flags = @($trip.exclude_flags)
        note          = $trip.note
        stop_times    = @($newSt)
    })
}

# 6. 出力JSON組み立て
$master = [PSCustomObject]@{
    meta = [PSCustomObject]@{
        generated_at            = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        revision_date           = $tt.meta.revision_date
        operator                = "岩手県交通株式会社 一関営業所"
        source_timetable        = "DiaDesk/data/timetable.json (全13PDF統合)"
        source_fares            = "DiaDesk/fares/fare_table.pdf (料金表PDF補完)"
        total_stops             = $stopsList.Count
        complemented_stop_count = $complementedStops.Count
        complemented_trip_count = $complementedTripCount
        complemented_stops      = @($complementedStops)
    }
    stops  = @($stopsList)
    routes = @($tt.routes)
    trips  = @($outTrips)
}

$jsonText = $master | ConvertTo-Json -Depth 10
[System.IO.File]::WriteAllText($OutJson, $jsonText, (New-Object System.Text.UTF8Encoding($false)))

# file:// 直接起動でもブラウザのCORS制限を受けず読み込める JS 形式も同時出力
$OutJs = [System.IO.Path]::ChangeExtension($OutJson, ".js")
$jsText = "window.__MASTER_TIMETABLE__ = " + $jsonText + ";`n"
[System.IO.File]::WriteAllText($OutJs, $jsText, (New-Object System.Text.UTF8Encoding($false)))

Write-Host "============================================================"
Write-Host "マスターデータ生成完了: $OutJson"
Write-Host "総停留所数: $($stopsList.Count)（料金表PDFからの新規補完: $($complementedStops.Count) 停留所）"
Write-Host "総便数    : $($outTrips.Count)（途中停を按分補完した便: $complementedTripCount 便）"
Write-Host "新規補完停留所:"
foreach ($cs in $complementedStops) {
    Write-Host "  + $($cs.name) [$($cs.route)]"
}
Write-Host "============================================================"
