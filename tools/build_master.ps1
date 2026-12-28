# 一関営業所管内 時刻表マスターデータ生成スクリプト (tools/build_master.ps1)
# 基本三角料金表（fare_table.pdf / fares.json）を基準（正）として停留所マスターを構築し、
# 旧バス停（一関駅口 等）の除去・旧名称の正式名称統一（促進住宅前 → 雇用促進住宅前）および
# 時刻表PDFに抜けがある途中停留所の区界比按分補完を行う。
param(
    [string]$TimetableJson = "",
    [string]$FaresJson     = "",
    [string]$OutJson       = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$ScriptDir   = Split-Path -Parent $MyInvocation.MyCommand.Path
$ProjectRoot = Split-Path -Parent $ScriptDir
$ProjectsDir = Split-Path -Parent $ProjectRoot

if ([string]::IsNullOrWhiteSpace($TimetableJson)) {
    $TimetableJson = Join-Path $ProjectsDir "DiaDesk\data\timetable.json"
}
if ([string]::IsNullOrWhiteSpace($FaresJson)) {
    $FaresJson = Join-Path $ProjectsDir "DiaDesk\data\fares.json"
}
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

function New-FareStopId([string]$name) {
    $md5 = [System.Security.Cryptography.MD5]::Create()
    $hashBytes = $md5.ComputeHash([System.Text.Encoding]::UTF8.GetBytes("fare:$name"))
    $hex = ([BitConverter]::ToString($hashBytes) -replace '-', '').ToLower().Substring(0, 8)
    return "fare_$hex"
}

# 1. 元データ読み込み
$tt = Get-Content -Raw -Encoding UTF8 $TimetableJson | ConvertFrom-Json
$fd = Get-Content -Raw -Encoding UTF8 $FaresJson | ConvertFrom-Json

# 旧名称・表記ゆれ → 三角料金表の正式名称への正規化マップ
$legacyNameToOfficial = @{
    "促進住宅前" = "雇用促進住宅前"
    "祥雲寺"     = "祥雲寺前"
    "願成寺"     = "願成寺前"
}

# 元 timetable.json の停留所索引
$ttStopById   = @{}
$ttStopByName = @{}
foreach ($s in $tt.stops) {
    $ttStopById[$s.id] = $s
    if (-not $ttStopByName.ContainsKey($s.name)) {
        $ttStopByName[$s.name] = $s
    }
}

# 2. 三角料金表（fares.json）を基準として正式停留所マスターを構築
$stopById          = @{}
$stopIdByName      = @{}
$fareStopNameSet   = New-Object 'System.Collections.Generic.HashSet[string]'
$stopsList         = New-Object System.Collections.ArrayList
$complementedStops = New-Object System.Collections.ArrayList
$normalizedAliases = New-Object System.Collections.ArrayList
$excludedLegacy    = New-Object System.Collections.ArrayList
$excludedLegacySet = New-Object 'System.Collections.Generic.HashSet[string]'

# 旧ID → 正式ID のリマップ表（例: sokushin_jutaku → 雇用促進住宅前 の正式ID）
$ttIdRemap = @{}

foreach ($tbl in $fd.tables) {
    if (-not $tbl.stop_to_zone) { continue }
    foreach ($prop in $tbl.stop_to_zone.PSObject.Properties) {
        $officialName = $prop.Name
        [void]$fareStopNameSet.Add($officialName)
        if ($stopIdByName.ContainsKey($officialName)) { continue }

        # timetable.json に同名の既存停留所があるか、または旧名称エイリアスがあるか確認
        $matchedTt = $null
        if ($ttStopByName.ContainsKey($officialName)) {
            $matchedTt = $ttStopByName[$officialName]
        } else {
            foreach ($kv in $legacyNameToOfficial.GetEnumerator()) {
                if ($kv.Value -eq $officialName -and $ttStopByName.ContainsKey($kv.Key)) {
                    $matchedTt = $ttStopByName[$kv.Key]
                    [void]$normalizedAliases.Add([PSCustomObject]@{
                        from = $kv.Key
                        to   = $officialName
                    })
                    break
                }
            }
        }

        if ($null -ne $matchedTt) {
            $sid = $matchedTt.id
            $entry = [PSCustomObject]@{
                id           = $sid
                name         = $officialName
                kana         = $matchedTt.kana
                is_hub       = [bool]$matchedTt.is_hub
                source       = "fare_table_pdf"
                fare_route   = $tbl.name
                complemented = $false
            }
            $ttIdRemap[$matchedTt.id] = $sid
        } else {
            # 時刻表PDFに載っていない三角料金表停留所（平泉循環線など）
            $sid = New-FareStopId $officialName
            $entry = [PSCustomObject]@{
                id           = $sid
                name         = $officialName
                kana         = ""
                is_hub       = $false
                source       = "fare_table_pdf"
                fare_route   = $tbl.name
                complemented = $true
            }
            [void]$complementedStops.Add([PSCustomObject]@{
                id    = $sid
                name  = $officialName
                route = $tbl.name
            })
        }

        $stopById[$sid] = $entry
        $stopIdByName[$officialName] = $sid
        [void]$stopsList.Add($entry)
    }
}

# 同名・別場所バス停の分離定義（竹山：一関平泉線 と 一関中心市街地循環線）
if ($stopById.ContainsKey("takeyama")) {
    $stopById["takeyama"].name = "竹山（一関平泉線）"
    $stopById["takeyama"] | Add-Member -NotePropertyName "sheet_title" -NotePropertyValue "「 竹山 」停留所" -Force
}
$takeyamaJunkai = [PSCustomObject]@{
    id           = "takeyama_junkai"
    name         = "竹山（循環線）"
    kana         = "たけやまじゅんかんせん"
    sheet_title  = "「 竹山 」停留所"
    is_hub       = $false
    source       = "fare_table_pdf"
    fare_route   = "一関中心市街地循環線"
    complemented = $false
}
$stopById["takeyama_junkai"] = $takeyamaJunkai
[void]$stopsList.Add($takeyamaJunkai)

# 旧名称エイリアスのIDもすべて正式IDへリマップ
foreach ($kv in $legacyNameToOfficial.GetEnumerator()) {
    if ($ttStopByName.ContainsKey($kv.Key) -and $stopIdByName.ContainsKey($kv.Value)) {
        $ttIdRemap[$ttStopByName[$kv.Key].id] = $stopIdByName[$kv.Value]
    }
}

# 3. ルートマップ作成 & 料金表の順序付き停留所リスト作成
$routeMap = @{}
foreach ($r in $tt.routes) { $routeMap[$r.route_id] = $r }

$fareTableByRoute = @{}
foreach ($tbl in $fd.tables) {
    if (-not $tbl.stop_to_zone) { continue }
    $ordered = New-Object System.Collections.ArrayList
    $idx = 0
    foreach ($prop in $tbl.stop_to_zone.PSObject.Properties) {
        $sname = $prop.Name
        $sid = $stopIdByName[$sname]
        if ($tbl.id -eq "ichinoseki_junkai_133" -and $sname -eq "竹山") {
            $sid = "takeyama_junkai"
        }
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

# fares.json 未展開だが fare_table.pdf (P5:129 須川温泉延長 / P14:138 大船渡・気仙沼一関線) に
# 現行掲載されている路線の停留所は保持し、それ以外の三角料金表非掲載停（一関駅口等）は旧停留所として除外する
function Test-ExtendedFarePdfRoute([string]$routeName) {
    return ($routeName -like "*須川温泉*" -or $routeName -like "*大船渡*" -or $routeName -like "*気仙沼*")
}

# 明確な旧停留所（三角料金表PDF全14ページに非掲載）
$explicitLegacyNames = New-Object 'System.Collections.Generic.HashSet[string]'
[void]$explicitLegacyNames.Add("一関駅口")

# 4. 各便の停留所を三角料金表基準で正規化・旧停留所除去・途中停按分補完
$outTrips = New-Object System.Collections.ArrayList
$complementedTripCount = 0
$extendedStopCount = 0

foreach ($trip in $tt.trips) {
    $r = $routeMap[$trip.route_id]
    $rName = if ($r) { [string]$r.route_name } else { "" }

    # 該当する三角料金表を検索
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

    $isExtendedPdfRoute = Test-ExtendedFarePdfRoute $rName

    # Step 4a: 停留所IDの正規化＆旧停留所の除去
    $cleanedSt = New-Object System.Collections.ArrayList
    foreach ($cur in @($trip.stop_times)) {
        $origStop = $ttStopById[$cur.stop_id]
        $origName = if ($origStop) { [string]$origStop.name } else { "" }

        # 明示的な旧停留所は全路線から除去
        if ($explicitLegacyNames.Contains($origName)) {
            if ($excludedLegacySet.Add($origName)) {
                [void]$excludedLegacy.Add([PSCustomObject]@{ id = $cur.stop_id; name = $origName; route = $rName })
            }
            continue
        }

        # 三角料金表の正式IDへリマップ済みの場合
        if ($ttIdRemap.ContainsKey($cur.stop_id)) {
            $mappedId = $ttIdRemap[$cur.stop_id]
            # 一関中心市街地循環線の「竹山」は別バス停 takeyama_junkai へ分離
            if ($mappedId -eq "takeyama" -and $rName -like "*循環*") {
                $mappedId = "takeyama_junkai"
            }
            [void]$cleanedSt.Add([PSCustomObject]@{
                stop_id      = $mappedId
                arrival      = $cur.arrival
                departure    = $cur.departure
                platform     = $cur.platform
                estimated    = $false
                complemented = $false
            })
            continue
        }

        # 三角料金表(fares.json)に未収録の停留所
        if ($isExtendedPdfRoute -and $null -ne $origStop) {
            # fare_table.pdf P5(129)/P14(138) の現行区間停留所として登録・保持
            if (-not $stopById.ContainsKey($origStop.id)) {
                $extEntry = [PSCustomObject]@{
                    id           = $origStop.id
                    name         = $origStop.name
                    kana         = $origStop.kana
                    is_hub       = [bool]$origStop.is_hub
                    source       = "fare_table_pdf_ext"
                    fare_route   = $rName
                    complemented = $false
                }
                $stopById[$origStop.id] = $extEntry
                $stopIdByName[$origStop.name] = $origStop.id
                [void]$stopsList.Add($extEntry)
                $extendedStopCount++
            }
            [void]$cleanedSt.Add([PSCustomObject]@{
                stop_id      = $origStop.id
                arrival      = $cur.arrival
                departure    = $cur.departure
                platform     = $cur.platform
                estimated    = $false
                complemented = $false
            })
        } else {
            # 三角料金表に存在しない旧停留所として除外
            if ($origName -and $excludedLegacySet.Add($origName)) {
                [void]$excludedLegacy.Add([PSCustomObject]@{ id = $cur.stop_id; name = $origName; route = $rName })
            }
        }
    }

    # Step 4b: 抜け途中停留所を三角料金表の区界比で按分補完
    $origSt = @($cleanedSt)
    $newSt = New-Object System.Collections.ArrayList

    if ($matchedFare -and $origSt.Count -ge 2) {
        $fMap = @{}
        foreach ($fs in $matchedFare.ordered) {
            if (-not $fMap.ContainsKey($fs.stop_id)) {
                $fMap[$fs.stop_id] = $fs
            }
        }

        $tripHadComplement = $false
        $existingInTrip = @{}
        foreach ($x in $origSt) { $existingInTrip[$x.stop_id] = $true }

        for ($i = 0; $i -lt $origSt.Count; $i++) {
            $cur = $origSt[$i]
            [void]$newSt.Add($cur)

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
                            $existingInTrip[$mid.stop_id] = $true
                            $tripHadComplement = $true
                        }
                    }
                }
            }
        }
        if ($tripHadComplement) { $complementedTripCount++ }
    } else {
        foreach ($cur in $origSt) { [void]$newSt.Add($cur) }
    }

    if ($newSt.Count -ge 2) {
        [void]$outTrips.Add([PSCustomObject]@{
            trip_id       = $trip.trip_id
            route_id      = $trip.route_id
            calendar      = $trip.calendar
            exclude_flags = @($trip.exclude_flags)
            note          = $trip.note
            stop_times    = @($newSt)
        })
    }
}

# 5. 出力JSON組み立て
$master = [PSCustomObject]@{
    meta = [PSCustomObject]@{
        generated_at            = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        revision_date           = $tt.meta.revision_date
        operator                = "岩手県交通株式会社 一関営業所"
        base_standard           = "基本三角料金表基準 (fare_table.pdf / fares.json)"
        source_fares            = "DiaDesk/data/fares.json (基本三角料金表 12路線・147停基準)"
        source_timetable        = "DiaDesk/data/timetable.json (全13PDF時刻結合)"
        total_stops             = $stopsList.Count
        fare_base_stop_count    = $fareStopNameSet.Count
        extended_pdf_stop_count = $extendedStopCount
        complemented_stop_count = $complementedStops.Count
        complemented_trip_count = $complementedTripCount
        excluded_legacy_count   = $excludedLegacy.Count
        excluded_legacy_stops   = @($excludedLegacy)
        normalized_aliases      = @($normalizedAliases)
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
Write-Host "三角料金表基準 マスターデータ生成完了: $OutJson"
Write-Host "総停留所数: $($stopsList.Count)（三角料金表基準: $($fareStopNameSet.Count) 停 + P5/P14延長区間: $extendedStopCount 停）"
Write-Host "総便数    : $($outTrips.Count)（途中停を按分補完した便: $complementedTripCount 便）"
Write-Host "正式名称へ統一した旧名称 ($($normalizedAliases.Count) 件):"
foreach ($na in $normalizedAliases) {
    Write-Host "  ~ $($na.from) -> $($na.to)"
}
Write-Host "除外した旧停留所 ($($excludedLegacy.Count) 件):"
foreach ($ex in $excludedLegacy) {
    Write-Host "  - $($ex.name) [$($ex.route)]"
}
Write-Host "============================================================"
