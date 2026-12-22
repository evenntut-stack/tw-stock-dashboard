<#
.SYNOPSIS
    TWSE Listed Stock Screener: Top 30 Trading Value + Record-High Monthly Revenue + Institutional & Futures Flows.
.DESCRIPTION
    1. Fetches daily trading data from TWSE (MI_INDEX for latest date, fallback STOCK_DAY_ALL).
    2. Fetches latest monthly revenue from TWSE Open API (t187ap05_L).
    3. Fetches market-wide & per-stock institutional flows (BFI82U & T86, 10-day cached) + TAIFEX TX foreign futures net OI (FinMind).
    4. Checks all-time monthly revenue high via FinMind TaiwanStockMonthRevenue (with local JSON cache).
    5. Outputs Markdown report, CSV (UTF-8 BOM), and Light-Mode Interactive HTML Dashboard to ./reports/.
#>

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$BaseDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ReportsDir = Join-Path $BaseDir "reports"
$CacheFile = Join-Path $BaseDir "revenue_history_cache.json"
$InstCacheFile = Join-Path $BaseDir "institutional_cache.json"
$PrevTradeCacheFile = Join-Path $BaseDir "prev_trade_cache.json"
$HistoryCacheFile = Join-Path $BaseDir "screener_history_cache.json"

if (-not (Test-Path $ReportsDir)) {
    New-Item -ItemType Directory -Path $ReportsDir -Force | Out-Null
}

function Get-Utf8Json {
    param([string]$Url, [int]$TimeoutSec = 30)
    $wc = New-Object System.Net.WebClient
    $wc.Encoding = [System.Text.Encoding]::UTF8
    $wc.Headers.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
    $raw = $wc.DownloadString($Url)
    return ($raw | ConvertFrom-Json)
}

function Parse-Double {
    param($Val)
    if ($null -eq $Val) { return 0.0 }
    $s = ($Val.ToString()).Replace(",", "").Trim()
    if ($s -eq "" -or $s -eq "-" -or $s -eq "--" -or $s -eq "N/A") { return 0.0 }
    $out = 0.0
    if ([double]::TryParse($s, [ref]$out)) { return $out }
    return 0.0
}

function Write-TextSafe {
    param([string]$Path, [string]$Content, [System.Text.Encoding]$Encoding)
    try {
        [System.IO.File]::WriteAllText($Path, $Content, $Encoding)
    } catch {
        Write-Warning "無法寫入 $Path（可能正被 Excel 或其他程式開啟）：$_"
    }
}

function Get-Streak {
    param([double[]]$ValuesNewestFirst)
    if (-not $ValuesNewestFirst -or $ValuesNewestFirst.Count -eq 0) { return 0 }
    $first = $ValuesNewestFirst[0]
    if ($first -eq 0) { return 0 }
    $dir = if ($first -gt 0) { 1 } else { -1 }
    $cnt = 0
    foreach ($v in $ValuesNewestFirst) {
        if (($dir -gt 0 -and $v -gt 0) -or ($dir -lt 0 -and $v -lt 0)) {
            $cnt++
        } else {
            break
        }
    }
    return $cnt * $dir
}

Write-Host "[1/5] Fetching TWSE daily trading data (checking latest MI_INDEX & STOCK_DAY_ALL)..."
$stockDayAll = @()
$tradeDateStr = ""
$tradeDateRoc = ""
$tradeYmd = ""
$taiexClose = $null
$taiexChange = $null
$taiexChangePct = $null

$todayYmd = (Get-Date).ToString("yyyyMMdd")
try {
    $miUrl = "https://www.twse.com.tw/rwd/zh/afterTrading/MI_INDEX?response=json&date=$todayYmd&type=ALLBUT0999"
    $mi = Get-Utf8Json -Url $miUrl
    if ($mi.stat -eq "OK" -and $mi.tables) {
        $idxTbl = $mi.tables | Where-Object { $_.title -match "價格指數\(臺灣證券交易所\)" } | Select-Object -First 1
        if ($idxTbl -and $idxTbl.data) {
            $taiexRow = $idxTbl.data | Where-Object { ([string]$_[0]).Trim() -eq "發行量加權股價指數" } | Select-Object -First 1
            if ($taiexRow) {
                $taiexClose = Parse-Double $taiexRow[1]
                $tSign = [string]$taiexRow[2]
                $tDiff = Parse-Double $taiexRow[3]
                $taiexChange = if ($tSign -match "-") { -$tDiff } else { $tDiff }
                $taiexChangePct = Parse-Double $taiexRow[4]
                Write-Host "  -> TAIEX: $taiexClose ($taiexChange / $taiexChangePct%)"
            }
        }
        $tbl = $mi.tables | Where-Object { $_.title -match "每日收盤行情" } | Select-Object -First 1
        if ($tbl -and $tbl.data -and $tbl.data.Count -gt 0) {
            $tradeYmd = $mi.date.Trim()
            $tradeDateStr = "$($tradeYmd.Substring(0,4))-$($tradeYmd.Substring(4,2))-$($tradeYmd.Substring(6,2))"
            $rocY = [int]($tradeYmd.Substring(0,4)) - 1911
            $tradeDateRoc = "$rocY$($tradeYmd.Substring(4,4))"
            $list = New-Object System.Collections.Generic.List[object]
            foreach ($row in $tbl.data) {
                $signHtml = [string]$row[9]
                $diffVal = Parse-Double $row[10]
                $chgSigned = if ($signHtml -match "-") { -$diffVal } else { $diffVal }
                $list.Add([PSCustomObject]@{
                    Date         = $tradeDateRoc
                    Code         = ([string]$row[0]).Trim()
                    Name         = ([string]$row[1]).Trim()
                    TradeVolume  = ([string]$row[2]).Replace(",", "").Trim()
                    TradeValue   = ([string]$row[4]).Replace(",", "").Trim()
                    ClosingPrice = ([string]$row[8]).Replace(",", "").Trim()
                    Change       = $chgSigned.ToString()
                })
            }
            $stockDayAll = $list.ToArray()
            Write-Host "  -> Using MI_INDEX for $tradeDateStr (ROC $tradeDateRoc), records: $($stockDayAll.Count)"
        }
    }
} catch {
    Write-Host "  -> MI_INDEX for $todayYmd not available yet, falling back to STOCK_DAY_ALL..."
}

if (-not $stockDayAll -or $stockDayAll.Count -eq 0) {
    $stockDayAll = Get-Utf8Json -Url "https://openapi.twse.com.tw/v1/exchangeReport/STOCK_DAY_ALL"
    if (-not $stockDayAll -or $stockDayAll.Count -eq 0) {
        throw "Failed to fetch STOCK_DAY_ALL or empty response."
    }
    $tradeDateRoc = $stockDayAll[0].Date
    $tradeYear = [int]($tradeDateRoc.Substring(0, 3)) + 1911
    $tradeMonth = $tradeDateRoc.Substring(3, 2)
    $tradeDay = $tradeDateRoc.Substring(5, 2)
    $tradeDateStr = "$tradeYear-$tradeMonth-$tradeDay"
    $tradeYmd = "$tradeYear$tradeMonth$tradeDay"
    Write-Host "  -> Latest TWSE trade date (STOCK_DAY_ALL): $tradeDateStr (ROC $tradeDateRoc), records: $($stockDayAll.Count)"
}

Write-Host "[2/5] Fetching TWSE monthly revenue data (t187ap05_L + MOPS early-release overlay)..."
$revAll = Get-Utf8Json -Url "https://openapi.twse.com.tw/v1/opendata/t187ap05_L"
if (-not $revAll -or $revAll.Count -eq 0) {
    throw "Failed to fetch t187ap05_L or empty response."
}

$revMap = @{}
$latestRevYm = ""
foreach ($r in $revAll) {
    $code = $r.'公司代號'.Trim()
    if ($code) {
        if (-not $latestRevYm -and $r.'資料年月') {
            $latestRevYm = $r.'資料年月'.Trim()
        }
        $revMap[$code] = [PSCustomObject]@{
            Industry       = ([string]$r.'產業別').Trim()
            CurRevThousand = Parse-Double $r.'營業收入-當月營收'
            PrevRevThousand= Parse-Double $r.'營業收入-上月營收'
            MoM            = Parse-Double $r.'營業收入-上月比較增減(%)'
            YoY            = Parse-Double $r.'營業收入-去年同月增減(%)'
            RevYear        = 0
            RevMonth       = 0
            RevYm          = ""
            IsLatestOverlay= $false
        }
    }
}
$baseRevYear = [int]($latestRevYm.Substring(0, 3)) + 1911
$baseRevMonth = [int]($latestRevYm.Substring(3, 2))
$baseRevYmStr = "$baseRevYear-$($baseRevMonth.ToString('00'))"
foreach ($k in @($revMap.Keys)) {
    $revMap[$k].RevYear = $baseRevYear
    $revMap[$k].RevMonth = $baseRevMonth
    $revMap[$k].RevYm = $baseRevYmStr
}
Write-Host "  -> Base revenue month (t187ap05_L): $baseRevYmStr (ROC $latestRevYm), listed companies: $($revMap.Count)"

# Check MOPS static HTML for next month's early-release revenue (e.g. 11月營收 announced during Dec 1-10)
$nextRevDate = (New-Object datetime($baseRevYear, $baseRevMonth, 1)).AddMonths(1)
$nextRevYear = $nextRevDate.Year
$nextRevMonth = $nextRevDate.Month
$nextRevRocY = $nextRevYear - 1911
$nextRevYmStr = "$nextRevYear-$($nextRevMonth.ToString('00'))"
$mopsUpdatedCount = 0
$curCalYm = (Get-Date).Year * 100 + (Get-Date).Month
if (($nextRevYear * 100 + $nextRevMonth) -lt $curCalYm) {
    if ($PSVersionTable.PSVersion.Major -ge 6) { [System.Text.Encoding]::RegisterProvider([System.Text.CodePagesEncodingProvider]::Instance) }
    $cp950 = [System.Text.Encoding]::GetEncoding(950)
    $wcMops = New-Object System.Net.WebClient
    $wcMops.Headers.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
    foreach ($suffix in @("0", "1")) {
        $mopsUrl = "https://mopsov.twse.com.tw/nas/t21/sii/t21sc03_${nextRevRocY}_${nextRevMonth}_${suffix}.html"
        try {
            $bytes = $wcMops.DownloadData($mopsUrl)
            $html = $cp950.GetString($bytes)
            $rowMatches = [regex]::Matches($html, '<tr[^>]*align=right[^>]*>(.*?)</tr>', 'Singleline,IgnoreCase')
            foreach ($rm in $rowMatches) {
                $tdMatches = [regex]::Matches($rm.Groups[1].Value, '<td[^>]*>(.*?)</td>', 'Singleline,IgnoreCase')
                if ($tdMatches.Count -lt 7) { continue }
                $c = (($tdMatches[0].Groups[1].Value -replace '<[^>]+>', '') -replace '&nbsp;', '').Trim()
                if ($c -notmatch '^\d{4,6}$') { continue }
                if (-not $revMap.ContainsKey($c)) { continue }
                $curRevStr = (($tdMatches[2].Groups[1].Value -replace '<[^>]+>', '') -replace '&nbsp;', '').Trim()
                $prevRevStr = (($tdMatches[3].Groups[1].Value -replace '<[^>]+>', '') -replace '&nbsp;', '').Trim()
                $momStr = (($tdMatches[5].Groups[1].Value -replace '<[^>]+>', '') -replace '&nbsp;', '').Trim()
                $yoyStr = (($tdMatches[6].Groups[1].Value -replace '<[^>]+>', '') -replace '&nbsp;', '').Trim()
                $curVal = Parse-Double $curRevStr
                if ($curVal -le 0) { continue }
                $entry = $revMap[$c]
                $entry.CurRevThousand = $curVal
                $entry.PrevRevThousand = Parse-Double $prevRevStr
                $entry.MoM = Parse-Double $momStr
                $entry.YoY = Parse-Double $yoyStr
                $entry.RevYear = $nextRevYear
                $entry.RevMonth = $nextRevMonth
                $entry.RevYm = $nextRevYmStr
                $entry.IsLatestOverlay = $true
                $mopsUpdatedCount++
            }
        } catch {
            Write-Host "  -> MOPS $nextRevYmStr (type $suffix) not available: $($_.Exception.Message)"
        }
    }
}

$revYmStr = if ($mopsUpdatedCount -gt 0) { "$nextRevYmStr (已公布 $mopsUpdatedCount 家) / $baseRevYmStr" } else { $baseRevYmStr }
$latestOverlayYm = if ($mopsUpdatedCount -gt 0) { $nextRevYmStr } else { $baseRevYmStr }
if ($mopsUpdatedCount -gt 0) {
    Write-Host "  -> MOPS early-release overlay ($nextRevYmStr): updated $mopsUpdatedCount listed companies!"
}

# Load or initialize historical revenue cache (keyed by Code_YYYY-MM for multi-month safety)
$cache = @{ rev_ym = $latestRevYm; stocks = @{} }
if (Test-Path $CacheFile) {
    try {
        $loaded = Get-Content -Path $CacheFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($loaded.stocks) {
            foreach ($prop in $loaded.stocks.PSObject.Properties) {
                if ($prop.Name -match '_') {
                    $cache.stocks[$prop.Name] = $prop.Value
                } elseif ($loaded.rev_ym -eq $latestRevYm) {
                    $cache.stocks["$($prop.Name)_$baseRevYmStr"] = $prop.Value
                }
            }
            Write-Host "  -> Loaded revenue cache ($($cache.stocks.Count) stock-month entries cached)"
        }
    } catch { }
}

function Test-HistoricalHighRevenue {
    param(
        [string]$Code,
        [double]$CurrentRevThousand,
        [double]$PrevMonthRevThousand,
        [double]$MomPct,
        [double]$YoyPct,
        [int]$StockRevYear,
        [int]$StockRevMonth
    )
    if ($CurrentRevThousand -le 0 -or $MomPct -le 0 -or $YoyPct -le 0) {
        return [PSCustomObject]@{ is_high = $false; prev_max_thousand = $null; months_checked = 0; source = "math_filter" }
    }
    $sYm = "$StockRevYear-$($StockRevMonth.ToString('00'))"
    $cacheKey = "${Code}_${sYm}"
    if ($cache.stocks.ContainsKey($cacheKey)) { return $cache.stocks[$cacheKey] }

    $url = "https://api.finmindtrade.com/api/v4/data?dataset=TaiwanStockMonthRevenue&data_id=$Code&start_date=2010-01-01"
    try {
        $fm = Get-Utf8Json -Url $url -TimeoutSec 20
        if ($fm.status -ne 200 -or -not $fm.data -or $fm.data.Count -eq 0) {
            return [PSCustomObject]@{ is_high = $false; prev_max_thousand = $null; months_checked = 0; source = "finmind_empty" }
        }
        $prevMax = if ($PrevMonthRevThousand -gt 0) { $PrevMonthRevThousand } else { 0.0 }
        $cnt = 0
        foreach ($d in $fm.data) {
            $y = [int]$d.revenue_year; $m = [int]$d.revenue_month
            if (($y -lt $StockRevYear) -or ($y -eq $StockRevYear -and $m -lt $StockRevMonth)) {
                $valThousand = ([double]$d.revenue) / 1000.0
                if ($valThousand -gt $prevMax) { $prevMax = $valThousand }
                $cnt++
            }
        }
        $isHigh = ($cnt -gt 0) -and ($CurrentRevThousand -gt $prevMax)
        $res = [PSCustomObject]@{
            is_high = $isHigh; prev_max_thousand = [math]::Round($prevMax, 0); months_checked = $cnt; source = "finmind"
        }
        $cache.stocks[$cacheKey] = $res
        Start-Sleep -Milliseconds 120
        return $res
    } catch {
        return [PSCustomObject]@{ is_high = $false; prev_max_thousand = $null; months_checked = 0; source = "finmind_error" }
    }
}

Write-Host "[3/5] Fetching institutional flows (BFI82U, T86) & foreign TX futures OI..."
$instCache = @{}
if (Test-Path $InstCacheFile) {
    try {
        $loadedInst = Get-Content -Path $InstCacheFile -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($prop in $loadedInst.PSObject.Properties) {
            $instCache[$prop.Name] = $prop.Value
        }
    } catch { }
}

# Fetch last 10 trading days of BFI82U and T86 (cached by YYYYMMDD)
$anchorDate = [datetime]::ParseExact($tradeYmd, "yyyyMMdd", $null)
$tradingDaysList = New-Object System.Collections.Generic.List[string]
for ($offset = 0; $offset -lt 22 -and $tradingDaysList.Count -lt 10; $offset++) {
    $dt = $anchorDate.AddDays(-$offset)
    if ($dt.DayOfWeek -eq [DayOfWeek]::Saturday -or $dt.DayOfWeek -eq [DayOfWeek]::Sunday) { continue }
    $ymd = $dt.ToString("yyyyMMdd")

    if ($instCache.ContainsKey($ymd) -and $instCache[$ymd].market -and $instCache[$ymd].stocks) {
        $tradingDaysList.Add($ymd)
        continue
    }

    try {
        $bfi = Get-Utf8Json -Url "https://www.twse.com.tw/rwd/zh/fund/BFI82U?response=json&dayDate=$ymd&type=day"
        if ($bfi.stat -ne "OK" -or -not $bfi.data) { continue }

        $foreignNet = 0.0; $trustNet = 0.0; $dealerNet = 0.0; $totalNet = 0.0
        foreach ($r in $bfi.data) {
            $name = [string]$r[0]
            $net = Parse-Double $r[3]
            if ($name -match "外資及陸資|外資自營商") { $foreignNet += $net }
            elseif ($name -match "投信") { $trustNet += $net }
            elseif ($name -match "自營商") { $dealerNet += $net }
            elseif ($name -match "合計") { $totalNet = $net }
        }

        $t86 = Get-Utf8Json -Url "https://www.twse.com.tw/rwd/zh/fund/T86?response=json&date=$ymd&selectType=ALLBUT0999"
        if ($t86.stat -ne "OK" -or -not $t86.data) { continue }

        $stockInst = @{}
        foreach ($row in $t86.data) {
            $c = ([string]$row[0]).Trim()
            if (-not $revMap.ContainsKey($c)) { continue }
            $fLots = [math]::Round(((Parse-Double $row[4]) + (Parse-Double $row[7])) / 1000.0, 0)
            $tLots = [math]::Round((Parse-Double $row[10]) / 1000.0, 0)
            $allLots = [math]::Round((Parse-Double $row[18]) / 1000.0, 0)
            $stockInst[$c] = @($fLots, $tLots, $allLots)
        }

        $instCache[$ymd] = [PSCustomObject]@{
            market = [PSCustomObject]@{
                foreign_billion = [math]::Round($foreignNet / 100000000.0, 2)
                trust_billion   = [math]::Round($trustNet / 100000000.0, 2)
                dealer_billion  = [math]::Round($dealerNet / 100000000.0, 2)
                total_billion   = [math]::Round($totalNet / 100000000.0, 2)
            }
            stocks = $stockInst
        }
        $tradingDaysList.Add($ymd)
        Start-Sleep -Milliseconds 250
    } catch {
        Write-Warning "Failed fetching institutional data for ${ymd}: $_"
    }
}

# Keep only last 12 dates in institutional cache to keep file small
$sortedCachedDates = @($instCache.Keys | Sort-Object -Descending | Select-Object -First 12)
$trimmedInstCache = [ordered]@{}
foreach ($k in $sortedCachedDates) { $trimmedInstCache[$k] = $instCache[$k] }
Write-TextSafe -Path $InstCacheFile -Content ($trimmedInstCache | ConvertTo-Json -Depth 4 -Compress) -Encoding ([System.Text.Encoding]::UTF8)

# Fetch/load previous trading day's TradeValue (Billion) for all stocks
$prevTvMap = @{}
$prevTradeYmd = ($tradingDaysList | Where-Object { $_ -lt $tradeYmd } | Select-Object -First 1)
if ($prevTradeYmd) {
    $loadedPrev = $false
    if (Test-Path $PrevTradeCacheFile) {
        try {
            $pc = Get-Content -Path $PrevTradeCacheFile -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($pc.date -eq $prevTradeYmd -and $pc.values) {
                foreach ($prop in $pc.values.PSObject.Properties) {
                    $prevTvMap[$prop.Name] = [double]$prop.Value
                }
                $loadedPrev = $true
                Write-Host "  -> Loaded previous day ($prevTradeYmd) trade value cache ($($prevTvMap.Count) stocks)"
            }
        } catch { }
    }
    if (-not $loadedPrev) {
        try {
            $prevMiUrl = "https://www.twse.com.tw/rwd/zh/afterTrading/MI_INDEX?response=json&date=$prevTradeYmd&type=ALLBUT0999"
            $prevMi = Get-Utf8Json -Url $prevMiUrl
            if ($prevMi.stat -eq "OK" -and $prevMi.tables) {
                $prevTbl = $prevMi.tables | Where-Object { $_.title -match "每日收盤行情" } | Select-Object -First 1
                if ($prevTbl -and $prevTbl.data) {
                    foreach ($row in $prevTbl.data) {
                        $c = ([string]$row[0]).Trim()
                        $tvVal = Parse-Double $row[4]
                        if ($c -and $tvVal -gt 0) {
                            $prevTvMap[$c] = [math]::Round($tvVal / 100000000.0, 2)
                        }
                    }
                    $pcObj = [PSCustomObject]@{ date = $prevTradeYmd; values = $prevTvMap }
                    Write-TextSafe -Path $PrevTradeCacheFile -Content ($pcObj | ConvertTo-Json -Depth 3 -Compress) -Encoding ([System.Text.Encoding]::UTF8)
                    Write-Host "  -> Fetched & cached previous day ($prevTradeYmd) trade values ($($prevTvMap.Count) stocks)"
                }
            }
        } catch {
            Write-Warning "Failed fetching previous trading day MI_INDEX ($prevTradeYmd): $_"
        }
    }
}

# Compute market-wide streaks
$mktForeignSeries = @($tradingDaysList | ForEach-Object { [double]$instCache[$_].market.foreign_billion })
$mktTrustSeries   = @($tradingDaysList | ForEach-Object { [double]$instCache[$_].market.trust_billion })
$mktForeignStreak = Get-Streak $mktForeignSeries
$mktTrustStreak   = Get-Streak $mktTrustSeries
$todayMkt = $instCache[$tradingDaysList[0]].market

# Fetch TAIFEX Foreign TX Futures Net OI via FinMind
$txStart = $anchorDate.AddDays(-20).ToString("yyyy-MM-dd")
$txNetOI = 0; $txPrevNetOI = 0; $txChange = 0; $txDate = $tradeDateStr
$txHistory = @()
try {
    $fmTx = Get-Utf8Json -Url "https://api.finmindtrade.com/api/v4/data?dataset=TaiwanFuturesInstitutionalInvestors&data_id=TX&start_date=$txStart"
    if ($fmTx.status -eq 200 -and $fmTx.data) {
        $txForeign = @($fmTx.data | Where-Object { $_.institutional_investors -eq "外資" } | Sort-Object -Property date -Descending)
        if ($txForeign.Count -gt 0) {
            $txDate = $txForeign[0].date
            $txNetOI = [int]$txForeign[0].long_open_interest_balance_volume - [int]$txForeign[0].short_open_interest_balance_volume
            if ($txForeign.Count -gt 1) {
                $txPrevNetOI = [int]$txForeign[1].long_open_interest_balance_volume - [int]$txForeign[1].short_open_interest_balance_volume
                $txChange = $txNetOI - $txPrevNetOI
            }
            $txHistory = @($txForeign | Select-Object -First 5 | ForEach-Object {
                [PSCustomObject]@{
                    date = $_.date
                    net_oi = [int]$_.long_open_interest_balance_volume - [int]$_.short_open_interest_balance_volume
                }
            })
        }
    }
} catch {
    Write-Warning "Failed fetching TX futures OI: $_"
}

# Foreign Spot + Futures sync signal
$spotBull = ($todayMkt.foreign_billion -gt 0)
$futBull  = ($txChange -gt 0) # net OI moving positive = short covering / long adding
$syncSignal = if ($spotBull -and $futBull) {
    "同步偏多（現貨買超＋期貨空單回補/偏多）"
} elseif (-not $spotBull -and -not $futBull) {
    "同步偏空（現貨賣超＋期貨空單增加）"
} elseif ($spotBull -and -not $futBull) {
    "期現分歧（現貨買超，但期貨空單增加）"
} else {
    "期現分歧（現貨賣超，但期貨空單回補）"
}

# Quarter-end check (Mar, Jun, Sep, Dec)
$tMonth = $anchorDate.Month; $tDay = $anchorDate.Day
$isQuarterMonth = ($tMonth -in @(3, 6, 9, 12))
$quarterNote = if ($isQuarterMonth -and $tDay -ge 15) {
    "⚠️ 季底下半月提醒（$tMonth 月）：投信認養股須留意季底作帳拉抬或結帳獲利了結賣壓！"
} elseif ($isQuarterMonth) {
    "📌 本月為季底月（$tMonth 月），中下旬須留意投信作帳與結帳賣壓動向。"
} else {
    $nextQ = @(3, 6, 9, 12) | Where-Object { $_ -gt $tMonth } | Select-Object -First 1
    "目前非季底月（下一次季底作帳／結帳觀察月為 $nextQ 月）。"
}

Write-Host "[4/5] Merging & ranking TWSE listed stocks by TradeValue..."
$merged = New-Object System.Collections.Generic.List[object]
foreach ($s in $stockDayAll) {
    $code = $s.Code.Trim()
    if (-not $revMap.ContainsKey($code)) { continue }
    $r = $revMap[$code]
    $tv = Parse-Double $s.TradeValue
    $close = Parse-Double $s.ClosingPrice
    $chg = Parse-Double $s.Change
    $prevClose = $close - $chg
    $chgPct = if ($prevClose -gt 0) { ($chg / $prevClose) * 100.0 } else { 0.0 }

    $curRev = $r.CurRevThousand
    $prevMonthRev = $r.PrevRevThousand
    $mom = $r.MoM
    $yoy = $r.YoY

    # Per-stock institutional flows & streaks
    $fSeries = New-Object System.Collections.Generic.List[double]
    $tSeries = New-Object System.Collections.Generic.List[double]
    foreach ($d in $tradingDaysList) {
        $stMap = $instCache[$d].stocks
        $vals = $stMap.$code
        if ($vals) {
            $fSeries.Add([double]$vals[0])
            $tSeries.Add([double]$vals[1])
        } else {
            $fSeries.Add(0.0)
            $tSeries.Add(0.0)
        }
    }
    $todayInst = $instCache[$tradingDaysList[0]].stocks.$code
    $fLots = if ($todayInst) { [int]$todayInst[0] } else { 0 }
    $tLots = if ($todayInst) { [int]$todayInst[1] } else { 0 }
    $allLots = if ($todayInst) { [int]$todayInst[2] } else { 0 }

    $tvBillion = [math]::Round($tv / 100000000.0, 2)
    $prevTvB = if ($prevTvMap.ContainsKey($code)) { [double]$prevTvMap[$code] } else { $null }
    $tvChgPct = if ($null -ne $prevTvB -and $prevTvB -gt 0) { [math]::Round((($tvBillion - $prevTvB) / $prevTvB) * 100.0, 1) } else { $null }

    $merged.Add([PSCustomObject]@{
        Code                  = $code
        Name                  = $s.Name.Trim()
        Industry              = $r.Industry
        Close                 = $close
        Change                = $chg
        ChangePct             = [math]::Round($chgPct, 2)
        TradeValue            = $tv
        TradeValueBillion     = $tvBillion
        PrevTradeValueBillion = $prevTvB
        TradeValueChgPct      = $tvChgPct
        RevYm                 = $r.RevYm
        RevYear               = $r.RevYear
        RevMonth              = $r.RevMonth
        IsLatestRev           = [bool]$r.IsLatestOverlay
        RevThousand           = $curRev
        PrevMonthRevThousand  = $prevMonthRev
        RevBillion            = [math]::Round($curRev / 100000.0, 2)
        MoM                   = [math]::Round($mom, 2)
        YoY                   = [math]::Round($yoy, 2)
        IsHistHigh            = $false
        RankByValue           = 0
        StreakDays            = 0
        ForeignLots           = $fLots
        ForeignStreak         = (Get-Streak $fSeries.ToArray())
        TrustLots             = $tLots
        TrustStreak           = (Get-Streak $tSeries.ToArray())
        TotalInstLots         = $allLots
    })
}

$sorted = $merged | Sort-Object -Property TradeValue -Descending
for ($i = 0; $i -lt $sorted.Count; $i++) { $sorted[$i].RankByValue = $i + 1 }

$top30 = @($sorted | Select-Object -First 30)

Write-Host "[5/5] Checking historical high revenue for Top 30 and finding 20 combined candidates..."
foreach ($item in $top30) {
    $chk = Test-HistoricalHighRevenue -Code $item.Code -CurrentRevThousand $item.RevThousand -PrevMonthRevThousand $item.PrevMonthRevThousand -MomPct $item.MoM -YoyPct $item.YoY -StockRevYear $item.RevYear -StockRevMonth $item.RevMonth
    $item.IsHistHigh = [bool]$chk.is_high
}
$strictIntersection = @($top30 | Where-Object { $_.IsHistHigh })

$histHighTop20 = New-Object System.Collections.Generic.List[object]
foreach ($item in $strictIntersection) { $histHighTop20.Add($item) }

$maxScan = [math]::Min(250, $sorted.Count)
for ($i = 30; $i -lt $maxScan -and $histHighTop20.Count -lt 20; $i++) {
    $item = $sorted[$i]
    $chk = Test-HistoricalHighRevenue -Code $item.Code -CurrentRevThousand $item.RevThousand -PrevMonthRevThousand $item.PrevMonthRevThousand -MomPct $item.MoM -YoyPct $item.YoY -StockRevYear $item.RevYear -StockRevMonth $item.RevMonth
    $item.IsHistHigh = [bool]$chk.is_high
    if ($item.IsHistHigh) { $histHighTop20.Add($item) }
}

$cacheObj = [PSCustomObject]@{
    rev_ym = $latestRevYm; updated_at = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss"); stocks = $cache.stocks
}
Write-TextSafe -Path $CacheFile -Content ($cacheObj | ConvertTo-Json -Depth 4) -Encoding ([System.Text.Encoding]::UTF8)

# Load or bootstrap screener history cache for StreakDays & historical comparison
$historyMap = @{}
if (Test-Path $HistoryCacheFile) {
    try {
        $loadedHist = Get-Content -Path $HistoryCacheFile -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($prop in $loadedHist.PSObject.Properties) {
            $historyMap[$prop.Name] = $prop.Value
        }
    } catch { }
}

# Bootstrap any missing past dates from reports/*_同時滿足名單.csv
$pastCsvFiles = Get-ChildItem -Path $ReportsDir -Filter "*_同時滿足名單.csv" -ErrorAction SilentlyContinue | Sort-Object Name
foreach ($csvF in $pastCsvFiles) {
    if ($csvF.Name -match "^(\d{4}-\d{2}-\d{2})_同時滿足名單\.csv$") {
        $dStr = $Matches[1]
        if ($dStr -eq $tradeDateStr -or $historyMap.ContainsKey($dStr)) { continue }
        try {
            $rows = Import-Csv -Path $csvF.FullName -Encoding UTF8
            $histTop20 = New-Object System.Collections.Generic.List[object]
            foreach ($r in $rows) {
                $histTop20.Add([PSCustomObject]@{
                    RankByValue           = [int](Parse-Double $r.'全市場成交值排名')
                    Code                  = ([string]$r.'代號').Trim()
                    Name                  = ([string]$r.'名稱').Trim()
                    Industry              = ([string]$r.'產業別').Trim()
                    Close                 = Parse-Double $r.'收盤價'
                    ChangePct             = Parse-Double $r.'漲跌幅(%)'
                    TradeValueBillion     = Parse-Double $r.'成交金額(億)'
                    PrevTradeValueBillion = $null
                    TradeValueChgPct      = $null
                    RevBillion            = Parse-Double $r.'當月營收(億)'
                    MoM                   = Parse-Double $r.'MoM(%)'
                    YoY                   = Parse-Double $r.'YoY(%)'
                    IsHistHigh            = $true
                    StreakDays            = 1
                    ForeignLots           = [int](Parse-Double $r.'外資(張)')
                    ForeignStreak         = [int](Parse-Double $r.'外資連買賣天數')
                    TrustLots             = [int](Parse-Double $r.'投信(張)')
                    TrustStreak           = [int](Parse-Double $r.'投信連買賣天數')
                    TotalInstLots         = [int](Parse-Double $r.'三大法人合計(張)')
                })
            }
            $pastStrict = ($histTop20 | Where-Object { $_.RankByValue -le 30 }).Count
            $pastMacro = [PSCustomObject]@{
                foreign_billion = 0; foreign_streak = 0; trust_billion = 0; trust_streak = 0
                dealer_billion = 0; total_billion = 0; tx_net_oi = 0; tx_change = 0
                tx_date = $dStr; sync_signal = "歷史紀錄"; quarter_note = "歷史紀錄（來自 CSV 匯入）"; is_quarter_warn = $false
            }
            $mdFile = Join-Path $ReportsDir "${dStr}_台股策略報告.md"
            $pastRevYm = $revYmStr
            if (Test-Path $mdFile) {
                $mdTxt = Get-Content -Path $mdFile -Raw -Encoding UTF8
                if ($mdTxt -match "最新營收月份\*\*：(\d{4}-\d{2})") { $pastRevYm = $Matches[1] }
                if ($mdTxt -match "外資現貨買賣超\*\*：([-\d\.]+)\s*億（\*\*連([買賣])(\d+)日") {
                    $pastMacro.foreign_billion = [double]$Matches[1]
                    $pastMacro.foreign_streak = if ($Matches[2] -eq "買") { [int]$Matches[3] } else { -[int]$Matches[3] }
                }
                if ($mdTxt -match "外資台指期未平倉淨額\*\*：\*\*([-\d,]+)\s*口\*\*（單日變動：([-\+\d,]+)\s*口，資料日：([\d-]+)") {
                    $pastMacro.tx_net_oi = [double]($Matches[1].Replace(",", ""))
                    $pastMacro.tx_change = [double]($Matches[2].Replace(",", ""))
                    $pastMacro.tx_date = $Matches[3]
                }
                if ($mdTxt -match "外資期現貨同步訊號\*\*：\*\*(.+?)\*\*") { $pastMacro.sync_signal = $Matches[1].Trim() }
                if ($mdTxt -match "投信現貨買賣超\*\*：([-\d\.]+)\s*億（\*\*連([買賣])(\d+)日") {
                    $pastMacro.trust_billion = [double]$Matches[1]
                    $pastMacro.trust_streak = if ($Matches[2] -eq "買") { [int]$Matches[3] } else { -[int]$Matches[3] }
                }
                if ($mdTxt -match "自營商買賣超\*\*：([-\d\.]+)\s*億｜\*\*三大法人合計\*\*：([-\d\.]+)\s*億") {
                    $pastMacro.dealer_billion = [double]$Matches[1]
                    $pastMacro.total_billion = [double]$Matches[2]
                }
                if ($mdTxt -match "季底提示\*\*：([^\r\n]+)") { $pastMacro.quarter_note = $Matches[1].Trim() }
            }
            $historyMap[$dStr] = [PSCustomObject]@{
                trade_date   = $dStr
                rev_ym       = $pastRevYm
                total_count  = $sorted.Count
                strict_count = $pastStrict
                macro        = $pastMacro
                top20        = $histTop20.ToArray()
                top30        = @()
            }
        } catch {
            Write-Warning "Failed bootstrapping history for ${dStr}: $_"
        }
    }
}

# Compute StreakDays for today's histHighTop20 based on prior dates in historyMap
$priorDates = @($historyMap.Keys | Where-Object { $_ -lt $tradeDateStr } | Sort-Object -Descending)
$streakByCode = @{}
foreach ($item in $histHighTop20) {
    $st = 1
    foreach ($pd in $priorDates) {
        $pdEntry = $historyMap[$pd]
        $foundInPd = $false
        if ($pdEntry -and $pdEntry.top20) {
            foreach ($pItem in $pdEntry.top20) {
                if ($pItem.Code -eq $item.Code) { $foundInPd = $true; break }
            }
        }
        if ($foundInPd) { $st++ } else { break }
    }
    $item.StreakDays = $st
    $streakByCode[$item.Code] = $st
}
foreach ($item in $top30) {
    if ($streakByCode.ContainsKey($item.Code)) {
        $item.StreakDays = $streakByCode[$item.Code]
    }
}

function Format-StreakText([int]$s) {
    if ($s -gt 0) { return "連買${s}日" }
    elseif ($s -lt 0) { return "連賣$([math]::Abs($s))日" }
    else { return "持平" }
}

# Generate Markdown Report
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# 台股上市策略日報（$tradeDateStr）")
[void]$sb.AppendLine("")
[void]$sb.AppendLine("- **交易資料日期**：$tradeDateStr（民國 $tradeDateRoc）｜ **最新營收月份**：$revYmStr")
[void]$sb.AppendLine("- **成交金額前 30 大 ∩ 營收創歷史新高**：**$($strictIntersection.Count) 檔**（前 20 策略名單已補齊 $($histHighTop20.Count) 檔）")
[void]$sb.AppendLine("")
[void]$sb.AppendLine("## 大盤法人籌碼與外資期貨空單")
[void]$sb.AppendLine("")
if ($null -ne $taiexClose) {
    $tArrow = if ($taiexChange -gt 0) { "▲ +" } elseif ($taiexChange -lt 0) { "▼ " } else { "" }
    $tPctSign = if ($taiexChangePct -gt 0) { "+" } else { "" }
    [void]$sb.AppendLine("- **加權指數 (TAIEX)**：**$($taiexClose.ToString('N2'))**（**$tArrow$($taiexChange.ToString('N2')) / $tPctSign$($taiexChangePct.ToString('0.00'))%**）")
}
[void]$sb.AppendLine("- **外資現貨買賣超**：$($todayMkt.foreign_billion) 億（**$(Format-StreakText $mktForeignStreak)**）")
[void]$sb.AppendLine("- **外資台指期未平倉淨額**：**$txNetOI 口**（單日變動：$txChange 口，資料日：$txDate）")
[void]$sb.AppendLine("- **外資期現貨同步訊號**：**$syncSignal**")
[void]$sb.AppendLine("- **投信現貨買賣超**：$($todayMkt.trust_billion) 億（**$(Format-StreakText $mktTrustStreak)**）")
[void]$sb.AppendLine("- **自營商買賣超**：$($todayMkt.dealer_billion) 億｜**三大法人合計**：$($todayMkt.total_billion) 億")
[void]$sb.AppendLine("- **季底提示**：$quarterNote")
[void]$sb.AppendLine("")

[void]$sb.AppendLine("## 營收創歷史新高＋成交金額前 20 大名單")
[void]$sb.AppendLine("")
[void]$sb.AppendLine("| 排名 | 代號 | 名稱 | 產業 | 收盤 | 漲跌(%) | 成交額(億) | 營收月份 | 營收(億) | MoM(%) | YoY(%) | 外資(張) | 投信(張) | 三大法人(張) |")
[void]$sb.AppendLine("|---:|---|---|---|---:|---:|---:|---|---:|---:|---:|---|---|---|")
foreach ($x in $histHighTop20) {
    $fTxt = "$($x.ForeignLots) ($(Format-StreakText $x.ForeignStreak))"
    $tTxt = "$($x.TrustLots) ($(Format-StreakText $x.TrustStreak))"
    [void]$sb.AppendLine("| $($x.RankByValue) | $($x.Code) | $($x.Name) | $($x.Industry) | $($x.Close) | $($x.ChangePct)% | $($x.TradeValueBillion) | $($x.RevYm) | $($x.RevBillion) | $($x.MoM)% | $($x.YoY)% | $fTxt | $tTxt | $($x.TotalInstLots) |")
}

$mdPath = Join-Path $ReportsDir "${tradeDateStr}_台股策略報告.md"
$latestMdPath = Join-Path $ReportsDir "latest_report.md"
$mdContent = $sb.ToString()
Write-TextSafe -Path $mdPath -Content $mdContent -Encoding ([System.Text.Encoding]::UTF8)
Write-TextSafe -Path $latestMdPath -Content $mdContent -Encoding ([System.Text.Encoding]::UTF8)

# Export CSV
$csvPath = Join-Path $ReportsDir "${tradeDateStr}_同時滿足名單.csv"
$csvRows = New-Object System.Collections.Generic.List[string]
$csvRows.Add("全市場成交值排名,代號,名稱,產業別,收盤價,漲跌幅(%),成交金額(億),昨日成交金額(億),成交額增減(%),連進天數,營收月份,當月營收(億),MoM(%),YoY(%),外資(張),外資連買賣天數,投信(張),投信連買賣天數,三大法人合計(張),是否為前30大")
foreach ($x in $histHighTop20) {
    $inTop30 = if ($x.RankByValue -le 30) { "是" } else { "否" }
    $prevTvOut = if ($null -ne $x.PrevTradeValueBillion) { $x.PrevTradeValueBillion } else { "" }
    $tvChgOut = if ($null -ne $x.TradeValueChgPct) { $x.TradeValueChgPct } else { "" }
    $csvRows.Add("$($x.RankByValue),$($x.Code),`"$($x.Name)`",`"$($x.Industry)`",$($x.Close),$($x.ChangePct),$($x.TradeValueBillion),$prevTvOut,$tvChgOut,$($x.StreakDays),$($x.RevYm),$($x.RevBillion),$($x.MoM),$($x.YoY),$($x.ForeignLots),$($x.ForeignStreak),$($x.TrustLots),$($x.TrustStreak),$($x.TotalInstLots),$inTop30")
}
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
Write-TextSafe -Path $csvPath -Content ($csvRows -join "`r`n") -Encoding $utf8Bom

# Save today's snapshot into screener_history_cache.json and export 歷史進榜紀錄總表.csv
$macroObj = [PSCustomObject]@{
    taiex_close     = $taiexClose
    taiex_change    = $taiexChange
    taiex_change_pct= $taiexChangePct
    foreign_billion = $todayMkt.foreign_billion
    foreign_streak  = $mktForeignStreak
    trust_billion   = $todayMkt.trust_billion
    trust_streak    = $mktTrustStreak
    dealer_billion  = $todayMkt.dealer_billion
    total_billion   = $todayMkt.total_billion
    tx_net_oi       = $txNetOI
    tx_change       = $txChange
    tx_date         = $txDate
    sync_signal     = $syncSignal
    quarter_note    = $quarterNote
    is_quarter_warn = ($isQuarterMonth -and $tDay -ge 15)
}

$todayEntry = [PSCustomObject]@{
    trade_date   = $tradeDateStr
    rev_ym       = $revYmStr
    total_count  = $sorted.Count
    strict_count = $strictIntersection.Count
    macro        = $macroObj
    top20        = $histHighTop20.ToArray()
    top30        = $top30
}
$historyMap[$tradeDateStr] = $todayEntry

$allHistDatesDesc = @($historyMap.Keys | Sort-Object -Descending)
$trimmedHistMap = [ordered]@{}
foreach ($hd in ($allHistDatesDesc | Select-Object -First 30)) {
    $trimmedHistMap[$hd] = $historyMap[$hd]
}
Write-TextSafe -Path $HistoryCacheFile -Content ($trimmedHistMap | ConvertTo-Json -Depth 5 -Compress) -Encoding ([System.Text.Encoding]::UTF8)

# Export master historical CSV (歷史進榜紀錄總表.csv) in BaseDir
$masterCsvPath = Join-Path $BaseDir "歷史進榜紀錄總表.csv"
$masterRows = New-Object System.Collections.Generic.List[string]
$masterRows.Add("交易日期,全市場成交值排名,代號,名稱,產業別,收盤價,漲跌幅(%),成交金額(億),昨日成交金額(億),成交額增減(%),連進天數,當月營收(億),MoM(%),YoY(%),外資(張),外資連買賣天數,投信(張),投信連買賣天數,三大法人合計(張),是否為前30大")
foreach ($hd in $allHistDatesDesc) {
    $entry = $historyMap[$hd]
    if (-not $entry -or -not $entry.top20) { continue }
    $sortedTop20 = @($entry.top20 | Sort-Object -Property RankByValue)
    foreach ($x in $sortedTop20) {
        $inTop30 = if ([int]$x.RankByValue -le 30) { "是" } else { "否" }
        $prevTvOut = if ($null -ne $x.PrevTradeValueBillion) { $x.PrevTradeValueBillion } else { "" }
        $tvChgOut = if ($null -ne $x.TradeValueChgPct) { $x.TradeValueChgPct } else { "" }
        $stOut = if ($null -ne $x.StreakDays) { $x.StreakDays } else { 1 }
        $masterRows.Add("$hd,$($x.RankByValue),$($x.Code),`"$($x.Name)`",`"$($x.Industry)`",$($x.Close),$($x.ChangePct),$($x.TradeValueBillion),$prevTvOut,$tvChgOut,$stOut,$($x.RevBillion),$($x.MoM),$($x.YoY),$($x.ForeignLots),$($x.ForeignStreak),$($x.TrustLots),$($x.TrustStreak),$($x.TotalInstLots),$inTop30")
    }
}
Write-TextSafe -Path $masterCsvPath -Content ($masterRows -join "`r`n") -Encoding $utf8Bom

# Generate Light-Mode Interactive HTML Dashboard
$historyJson = ($trimmedHistMap | ConvertTo-Json -Depth 5 -Compress)
$macroJson = $macroObj | ConvertTo-Json -Depth 3 -Compress

$htmlTemplate = @'
<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>台股上市策略儀表板 — __TRADE_DATE__</title>
<style>
  :root {
    --bg: #f4f6f9;
    --panel: #ffffff;
    --panel-2: #f8fafc;
    --border: #e2e8f0;
    --text: #0f172a;
    --muted: #64748b;
    --up: #dc2626;
    --up-bg: #fef2f2;
    --down: #059669;
    --down-bg: #ecfdf5;
    --gold: #b45309;
    --gold-bg: #fef3c7;
    --accent: #2563eb;
    --accent-bg: #eff6ff;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0; padding: 26px 22px;
    background: var(--bg); color: var(--text);
    font-family: "Segoe UI", "Microsoft JhengHei", system-ui, -apple-system, sans-serif;
    line-height: 1.5;
  }
  .container { max-width: 1260px; margin: 0 auto; }
  header {
    display: flex; flex-wrap: wrap; justify-content: space-between; align-items: flex-end;
    gap: 16px; margin-bottom: 18px; padding-bottom: 14px; border-bottom: 2px solid var(--border);
  }
  h1 { margin: 0; font-size: 1.48rem; font-weight: 700; color: #0f172a; }
  .subtitle { color: var(--muted); font-size: 0.88rem; margin-top: 4px; }
  .meta-pills { display: flex; flex-wrap: wrap; gap: 8px; }
  .pill {
    background: var(--panel); border: 1px solid var(--border);
    padding: 5px 12px; border-radius: 999px; font-size: 0.82rem; color: var(--muted);
  }
  .pill strong { color: var(--text); }

  .quarter-banner {
    padding: 10px 16px; border-radius: 10px; font-size: 0.88rem; font-weight: 600;
    margin-bottom: 16px; border: 1px solid var(--border); background: var(--panel);
    color: var(--muted);
  }
  .quarter-banner.warn {
    background: #fffbeb; border-color: #fcd34d; color: #92400e;
  }

  .kpi-grid {
    display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
    gap: 14px; margin-bottom: 18px;
  }
  .kpi-card {
    background: var(--panel); border: 1px solid var(--border); border-radius: 12px;
    padding: 15px 18px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
  }
  .kpi-card.taiex-up { border-left: 4px solid var(--up); background: linear-gradient(135deg, #ffffff 70%, #fef2f2 100%); }
  .kpi-card.taiex-down { border-left: 4px solid var(--down); background: linear-gradient(135deg, #ffffff 70%, #ecfdf5 100%); }
  .kpi-sub.up { color: var(--up); font-weight: 700; font-size: 0.86rem; }
  .kpi-sub.down { color: var(--down); font-weight: 700; font-size: 0.86rem; }
  .kpi-label { font-size: 0.8rem; color: var(--muted); margin-bottom: 5px; }
  .kpi-val { font-size: 1.45rem; font-weight: 700; font-variant-numeric: tabular-nums; }
  .kpi-sub { font-size: 0.78rem; color: var(--muted); margin-top: 4px; }

  .grid-2 {
    display: grid; grid-template-columns: 1fr 1.15fr; gap: 16px; margin-bottom: 18px;
  }
  @media (max-width: 920px) { .grid-2 { grid-template-columns: 1fr; } }

  .panel {
    background: var(--panel); border: 1px solid var(--border); border-radius: 12px;
    padding: 18px 20px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
  }
  .panel-title {
    font-size: 1rem; font-weight: 600; margin: 0 0 14px 0;
    display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;
  }
  .panel-title small { color: var(--muted); font-weight: 400; font-size: 0.8rem; }

  /* Industry Chart */
  .ind-list { display: flex; flex-direction: column; gap: 8px; }
  .ind-row {
    display: grid; grid-template-columns: 115px 1fr 115px; align-items: center; gap: 10px;
    cursor: pointer; padding: 5px 8px; border-radius: 8px; transition: background 0.15s;
  }
  .ind-row:hover, .ind-row.active { background: var(--accent-bg); }
  .ind-row.active { outline: 1px solid var(--accent); }
  .ind-name { font-size: 0.85rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; font-weight: 500; }
  .ind-bar-wrap { background: #e2e8f0; height: 11px; border-radius: 999px; overflow: hidden; }
  .ind-bar { height: 100%; border-radius: 999px; background: linear-gradient(90deg, #3b82f6, #6366f1); }
  .ind-stat { font-size: 0.78rem; color: var(--muted); text-align: right; font-variant-numeric: tabular-nums; }

  /* Institutional Macro Panel */
  .macro-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-bottom: 12px; }
  @media (max-width: 520px) { .macro-grid { grid-template-columns: 1fr; } }
  .macro-box {
    background: var(--panel-2); border: 1px solid var(--border); border-radius: 10px; padding: 10px 12px;
  }
  .macro-box .m-lbl { font-size: 0.78rem; color: var(--muted); }
  .macro-box .m-val { font-size: 1.12rem; font-weight: 700; margin: 2px 0; font-variant-numeric: tabular-nums; }
  .macro-box .m-sub { font-size: 0.76rem; color: var(--muted); }
  .macro-summary {
    background: var(--panel-2); border: 1px solid var(--border); border-radius: 10px;
    padding: 12px 14px; font-size: 0.85rem; line-height: 1.65;
  }
  .macro-summary-list {
    list-style: none; margin: 0; padding: 0; display: flex; flex-direction: column; gap: 6px;
  }
  .macro-summary-list li {
    display: flex; flex-wrap: wrap; gap: 4px; align-items: baseline;
  }
  .macro-summary-list .ms-key { color: var(--muted); font-weight: 600; white-space: nowrap; }
  .macro-summary-list .ms-val { color: var(--text); font-variant-numeric: tabular-nums; }
  .sync-pill {
    display: inline-block; background: var(--accent-bg); border: 1px solid #bfdbfe; color: #1e40af;
    border-radius: 6px; padding: 1px 8px; font-weight: 600; font-size: 0.83rem;
  }
  .quarter-note-box {
    margin-top: 8px; padding: 8px 11px; border-radius: 8px; font-size: 0.83rem; font-weight: 600;
    background: #fffbeb; border: 1px solid #fde68a; color: #92400e;
  }
  .quarter-note-box.normal {
    background: #f8fafc; border-color: var(--border); color: var(--muted); font-weight: 500;
  }
  .copy-btn {
    background: #ffffff; color: var(--accent); border: 1px solid #bfdbfe;
    padding: 4px 10px; border-radius: 7px; cursor: pointer; font-size: 0.78rem; font-weight: 600;
    transition: background 0.15s;
  }
  .copy-btn:hover { background: var(--accent-bg); }

  /* Toolbar & Table */
  .toolbar {
    display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center;
    gap: 12px; margin-bottom: 14px;
  }
  .tabs { display: flex; gap: 8px; }
  .tab-btn {
    background: var(--panel-2); color: var(--muted); border: 1px solid var(--border);
    padding: 8px 14px; border-radius: 8px; cursor: pointer; font-size: 0.86rem; font-weight: 600;
  }
  .tab-btn.active { background: var(--accent); color: #ffffff; border-color: var(--accent); }
  .filters { display: flex; flex-wrap: wrap; align-items: center; gap: 10px; }
  input[type="text"] {
    background: #ffffff; border: 1px solid #cbd5e1; color: var(--text);
    border-radius: 8px; padding: 7px 10px; font-size: 0.88rem; outline: none;
  }
  input[type="text"]:focus { border-color: var(--accent); }
  .chk-label { display: flex; align-items: center; gap: 5px; font-size: 0.83rem; color: var(--text); cursor: pointer; }
  .sort-btn, .reset-btn {
    background: #ffffff; color: var(--muted); border: 1px solid var(--border);
    padding: 6px 10px; border-radius: 8px; cursor: pointer; font-size: 0.8rem; font-weight: 600;
  }
  .sort-btn:hover, .reset-btn:hover { color: var(--text); border-color: #94a3b8; }
  .sort-btn.active { background: var(--accent-bg); color: var(--accent); border-color: #93c5fd; }
  .date-select {
    border: none; background: transparent; font-weight: 700; color: var(--text);
    font-size: 0.82rem; font-family: inherit; cursor: pointer; outline: none;
  }

  .table-wrap { overflow-x: auto; border-radius: 10px; border: 1px solid var(--border); }
  table { width: 100%; border-collapse: collapse; font-size: 0.86rem; font-variant-numeric: tabular-nums; }
  thead th {
    background: #f8fafc; color: var(--muted); font-weight: 600; text-align: right;
    padding: 10px 11px; border-bottom: 1px solid var(--border); cursor: pointer; user-select: none;
    white-space: nowrap;
  }
  thead th:nth-child(1) { text-align: center; }
  thead th:nth-child(2) { text-align: left; }
  thead th:hover { color: var(--text); }
  tbody tr { border-bottom: 1px solid #f1f5f9; transition: background 0.12s; }
  tbody tr:hover { background: #f8fafc; }
  td { padding: 9px 11px; text-align: right; white-space: nowrap; }
  td:nth-child(1) { text-align: center; }
  td:nth-child(2) { text-align: left; }
  .stock-main { font-weight: 600; color: var(--text); display: flex; align-items: center; gap: 4px; flex-wrap: wrap; }
  .stock-ind { font-size: 0.74rem; color: var(--muted); margin-top: 2px; }
  .sub-tv { font-size: 0.72rem; color: var(--muted); margin-top: 2px; font-weight: 400; }
  .up { color: var(--up); font-weight: 600; }
  .down { color: var(--down); font-weight: 600; }
  .flat { color: var(--muted); }
  .badge {
    display: inline-block; padding: 1px 6px; border-radius: 5px; font-size: 0.72rem; font-weight: 600;
  }
  .b-top30 { background: var(--accent-bg); color: var(--accent); border: 1px solid #bfdbfe; }
  .b-sub { background: #f1f5f9; color: var(--muted); border: 1px solid #e2e8f0; }
  .b-gold { background: var(--gold-bg); color: var(--gold); border: 1px solid #fde68a; }
  .b-high-new { background: #fef3c7; color: #b45309; border: 1px solid #f59e0b; font-weight: 700; }
  .b-high-base { background: #fffbeb; color: #92400e; border: 1px solid #fde68a; }
  tr.row-high-new { background: #fffdf5; }
  tr.row-high-new:hover { background: #fef9e7; }
  .b-new { background: #ecfdf5; color: #047857; border: 1px solid #a7f3d0; font-size: 0.68rem; padding: 0px 5px; }
  .b-streak-in { background: #f5f3ff; color: #6d28d9; border: 1px solid #ddd6fe; font-size: 0.68rem; padding: 0px 5px; }
  .b-streak-buy { background: var(--up-bg); color: var(--up); }
  .b-streak-sell { background: var(--down-bg); color: var(--down); }
  .b-rev-new { background: #dbeafe; color: #1d4ed8; border: 1px solid #93c5fd; font-size: 0.68rem; padding: 0px 5px; }
  .b-rev-base { background: #f1f5f9; color: #64748b; border: 1px solid #e2e8f0; font-size: 0.68rem; padding: 0px 5px; }
  .num-main { font-weight: 600; color: var(--text); }
  .growth-stack { display: flex; flex-direction: column; gap: 2px; align-items: flex-end; font-size: 0.8rem; line-height: 1.35; }
  .inst-stack { display: flex; flex-direction: column; gap: 2px; align-items: flex-end; font-size: 0.78rem; line-height: 1.35; }
  .inst-row { display: inline-flex; align-items: center; gap: 4px; }
  .inst-lbl { color: var(--muted); font-size: 0.72rem; font-weight: 500; }
</style>
</head>
<body>
<div class="container">
  <header>
    <div>
      <h1>台股上市量價營收與籌碼策略儀表板</h1>
      <div class="subtitle">成交金額排行 × 單月營收創歷史新高 × 外資期現貨與投信認養追蹤</div>
    </div>
    <div class="meta-pills">
      <span class="pill">交易日：<select id="dateSelect" class="date-select"></select></span>
      <span class="pill">營收月份：<strong id="revYmLabel">__REV_YM__</strong></span>
      <span class="pill">上市普通股：<strong id="totalCountLabel">__TOTAL_COUNT__ 檔</strong></span>
    </div>
  </header>

  <section class="kpi-grid" id="kpiGrid"></section>

  <section class="grid-2">
    <div class="panel">
      <div class="panel-title">
        <span>產業別統計圖（前 20 策略名單）</span>
        <small>點擊產業列可篩選下方表格</small>
      </div>
      <div class="ind-list" id="industryChart"></div>
    </div>

    <div class="panel">
      <div class="panel-title">
        <span>大盤法人籌碼與外資期貨空單</span>
        <button class="copy-btn" id="copyMacroBtn" type="button">複製摘要</button>
      </div>
      <div class="macro-grid" id="macroGrid"></div>
      <div class="macro-summary" id="macroSummary"></div>
    </div>
  </section>

  <section class="panel">
    <div class="toolbar">
      <div class="tabs">
        <button class="tab-btn active" data-tab="top20">營收創歷史新高＋成交值前 20 名單</button>
        <button class="tab-btn" data-tab="top30">上市成交金額前 30 大總覽</button>
      </div>
      <div class="filters">
        <label class="chk-label"><input type="checkbox" id="onlyLatestRev"> 僅看最新月營收</label>
        <label class="chk-label"><input type="checkbox" id="onlyNewEntry"> 僅看新進榜</label>
        <label class="chk-label"><input type="checkbox" id="onlyTrustBuy"> 投信連買(認養)</label>
        <label class="chk-label"><input type="checkbox" id="onlyForeignBuy"> 外資連買</label>
        <button class="sort-btn" id="sortStreakBtn" type="button">連續進榜排序</button>
        <input type="text" id="searchBox" placeholder="搜尋代號、名稱或產業...">
        <button class="reset-btn" id="resetFilter">重設</button>
      </div>
    </div>

    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th data-key="RankByValue">排名 ⇅</th>
            <th data-key="Code">個股 / 產業 ⇅</th>
            <th data-key="ChangePct">收盤 / 漲跌 ⇅</th>
            <th data-key="TradeValueBillion">成交額(億) ⇅</th>
            <th data-key="RevBillion">營收(億) ⇅</th>
            <th data-key="YoY">月 / 年增 ⇅</th>
            <th data-key="TotalInstLots">法人籌碼(張) ⇅</th>
          </tr>
        </thead>
        <tbody id="tableBody"></tbody>
      </table>
    </div>
  </section>
</div>

<script>
const HISTORY_BY_DATE = __HISTORY_JSON__;
const AVAILABLE_DATES = Object.keys(HISTORY_BY_DATE).sort().reverse();
let currentDate = AVAILABLE_DATES[0] || "__TRADE_DATE__";
let TOP20_DATA = [];
let TOP30_DATA = [];
let STRICT_COUNT = 0;
let MACRO = {};

let activeTab = "top20";
let selectedIndustry = null;
let sortKey = "RankByValue";
let sortAsc = true;

function loadDateData(dateStr) {
  currentDate = dateStr;
  const entry = HISTORY_BY_DATE[dateStr] || {};
  TOP20_DATA = entry.top20 || [];
  TOP30_DATA = entry.top30 || [];
  STRICT_COUNT = entry.strict_count || 0;
  MACRO = entry.macro || {};
  document.getElementById("revYmLabel").textContent = entry.rev_ym || "__REV_YM__";
  document.getElementById("totalCountLabel").textContent = `${entry.total_count || "__TOTAL_COUNT__"} 檔`;

  const top30Btn = document.querySelector('.tab-btn[data-tab="top30"]');
  if (top30Btn) {
    top30Btn.style.display = TOP30_DATA.length ? "" : "none";
    if (!TOP30_DATA.length && activeTab === "top30") {
      activeTab = "top20";
      document.querySelectorAll(".tab-btn").forEach(b => b.classList.toggle("active", b.dataset.tab === "top20"));
    }
  }
  selectedIndustry = null;
  renderHeaderPanels();
  renderIndustryChart();
  renderTable();
}

function initDateSelector() {
  const sel = document.getElementById("dateSelect");
  sel.innerHTML = AVAILABLE_DATES.map((d, idx) =>
    `<option value="${d}">${d}${idx === 0 ? " (最新)" : ""}</option>`
  ).join("");
  sel.value = currentDate;
  sel.addEventListener("change", () => loadDateData(sel.value));
}

function fmtPct(v) {
  const n = Number(v);
  return (n > 0 ? "+" : "") + n.toFixed(2) + "%";
}
function fmtSigned(v, unit = "") {
  const n = Number(v);
  return (n > 0 ? "+" : "") + n.toLocaleString() + unit;
}
function fmtStreak(s) {
  if (s > 0) return `<span class="badge b-streak-buy">連買${s}日</span>`;
  if (s < 0) return `<span class="badge b-streak-sell">連賣${Math.abs(s)}日</span>`;
  return "";
}

function renderHeaderPanels() {
  const avgChg = TOP20_DATA.reduce((a, b) => a + Number(b.ChangePct), 0) / (TOP20_DATA.length || 1);
  const trustAdoptCnt = TOP20_DATA.filter(x => Number(x.TrustStreak) >= 2).length;
  const fStreakTxt = MACRO.foreign_streak > 0 ? `連買${MACRO.foreign_streak}日` : (MACRO.foreign_streak < 0 ? `連賣${Math.abs(MACRO.foreign_streak)}日` : "持平");
  const tStreakTxt = MACRO.trust_streak > 0 ? `連買${MACRO.trust_streak}日` : (MACRO.trust_streak < 0 ? `連賣${Math.abs(MACRO.trust_streak)}日` : "持平");

  const kpis = [];
  if (MACRO.taiex_close !== null && MACRO.taiex_close !== undefined && Number(MACRO.taiex_close) > 0) {
    const tChg = Number(MACRO.taiex_change || 0);
    const tPct = Number(MACRO.taiex_change_pct || 0);
    const tCls = tChg > 0 ? "up" : (tChg < 0 ? "down" : "flat");
    const tCardCls = tChg > 0 ? "taiex-up" : (tChg < 0 ? "taiex-down" : "");
    const tArrow = tChg > 0 ? "▲ " : (tChg < 0 ? "▼ " : "");
    const tChgTxt = `${tArrow}${tChg > 0 ? "+" : ""}${tChg.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} (${fmtPct(tPct)})`;
    kpis.push({
      label: "加權指數 (TAIEX)",
      val: Number(MACRO.taiex_close).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
      sub: tChgTxt,
      cls: tCls,
      subCls: tCls,
      cardCls: tCardCls
    });
  }
  kpis.push(
    { label: "前30大 ∩ 營收創歷史新高", val: `${STRICT_COUNT} / 30 檔`, sub: "嚴格交集達標家數", cls: "up" },
    { label: "前 20 策略名單平均漲跌", val: fmtPct(avgChg), sub: "以成交值前20檔歷史新高股計算", cls: avgChg >= 0 ? "up" : "down" },
    { label: "外資台指期淨部位", val: `${Number(MACRO.tx_net_oi).toLocaleString()} 口`, sub: `單日變動 ${fmtSigned(MACRO.tx_change, " 口")}（${MACRO.tx_date}）`, cls: MACRO.tx_net_oi < 0 ? "down" : "up" },
    { label: "投信認養（連買 ≥ 2 日）", val: `${trustAdoptCnt} 檔`, sub: "前 20 策略名單中投信連續買超", cls: "" }
  );
  document.getElementById("kpiGrid").innerHTML = kpis.map(k => `
    <div class="kpi-card ${k.cardCls || ""}">
      <div class="kpi-label">${k.label}</div>
      <div class="kpi-val ${k.cls}">${k.val}</div>
      <div class="kpi-sub ${k.subCls || ""}">${k.sub}</div>
    </div>
  `).join("");

  const boxes = [
    { lbl: "外資現貨買賣超", val: `${fmtSigned(MACRO.foreign_billion)} 億`, cls: MACRO.foreign_billion >= 0 ? "up" : "down", sub: `連續動向：${fStreakTxt}` },
    { lbl: "投信現貨買賣超", val: `${fmtSigned(MACRO.trust_billion)} 億`, cls: MACRO.trust_billion >= 0 ? "up" : "down", sub: `連續動向：${tStreakTxt}` },
    { lbl: "自營商買賣超", val: `${fmtSigned(MACRO.dealer_billion)} 億`, cls: MACRO.dealer_billion >= 0 ? "up" : "down", sub: "含自行買賣與避險部位" },
    { lbl: "三大法人現貨合計", val: `${fmtSigned(MACRO.total_billion)} 億`, cls: MACRO.total_billion >= 0 ? "up" : "down", sub: "上市大盤今日總買賣超" }
  ];
  document.getElementById("macroGrid").innerHTML = boxes.map(b => `
    <div class="macro-box">
      <div class="m-lbl">${b.lbl}</div>
      <div class="m-val ${b.cls}">${b.val}</div>
      <div class="m-sub">${b.sub}</div>
    </div>
  `).join("");

  const fCls = MACRO.foreign_billion >= 0 ? "up" : "down";
  const tCls = MACRO.trust_billion >= 0 ? "up" : "down";
  const dCls = MACRO.dealer_billion >= 0 ? "up" : "down";
  const allCls = MACRO.total_billion >= 0 ? "up" : "down";
  const txCls = MACRO.tx_net_oi < 0 ? "down" : "up";
  const txChgCls = MACRO.tx_change >= 0 ? "up" : "down";
  const isQuarterMonth = String(MACRO.quarter_note || "").includes("季底月");

  document.getElementById("macroSummary").innerHTML = `
    <ul class="macro-summary-list">
      <li><span class="ms-key">外資現貨買賣超：</span><span class="ms-val"><strong class="${fCls}">${fmtSigned(MACRO.foreign_billion)} 億</strong>（${fStreakTxt}）</span></li>
      <li><span class="ms-key">外資台指期未平倉淨額：</span><span class="ms-val"><strong class="${txCls}">${Number(MACRO.tx_net_oi).toLocaleString()} 口</strong>（單日變動：<strong class="${txChgCls}">${fmtSigned(MACRO.tx_change)} 口</strong>，資料日：${MACRO.tx_date}）</span></li>
      <li><span class="ms-key">外資期現貨同步訊號：</span><span class="sync-pill">${MACRO.sync_signal}</span></li>
      <li><span class="ms-key">投信現貨買賣超：</span><span class="ms-val"><strong class="${tCls}">${fmtSigned(MACRO.trust_billion)} 億</strong>（${tStreakTxt}）</span></li>
      <li><span class="ms-key">自營商買賣超：</span><span class="ms-val"><strong class="${dCls}">${fmtSigned(MACRO.dealer_billion)} 億</strong> ｜ <span class="ms-key">三大法人合計：</span><strong class="${allCls}">${fmtSigned(MACRO.total_billion)} 億</strong></span></li>
    </ul>
    <div class="quarter-note-box ${isQuarterMonth ? "" : "normal"}">季底提示：${MACRO.quarter_note}</div>
  `;

  const copyBtn = document.getElementById("copyMacroBtn");
  if (copyBtn) {
    const plainSummary = [
      `大盤法人籌碼與外資期貨空單（${currentDate}）`,
      `外資現貨買賣超：${MACRO.foreign_billion} 億（${fStreakTxt}）`,
      `外資台指期未平倉淨額：${MACRO.tx_net_oi} 口（單日變動：${fmtSigned(MACRO.tx_change)} 口，資料日：${MACRO.tx_date}）`,
      `外資期現貨同步訊號：${MACRO.sync_signal}`,
      `投信現貨買賣超：${MACRO.trust_billion} 億（${tStreakTxt}）`,
      `自營商買賣超：${MACRO.dealer_billion} 億｜三大法人合計：${MACRO.total_billion} 億`,
      `季底提示：${MACRO.quarter_note}`
    ].join("\n");
    copyBtn.onclick = () => {
      navigator.clipboard.writeText(plainSummary).then(() => {
        copyBtn.textContent = "已複製 ✓";
        setTimeout(() => { copyBtn.textContent = "複製摘要"; }, 1800);
      });
    };
  }
}

function renderIndustryChart() {
  const map = {};
  TOP20_DATA.forEach(x => {
    if (!map[x.Industry]) map[x.Industry] = { count: 0, tv: 0 };
    map[x.Industry].count += 1;
    map[x.Industry].tv += Number(x.TradeValueBillion);
  });
  const rows = Object.entries(map).sort((a,b) => b[1].tv - a[1].tv);
  const maxTv = rows.length ? rows[0][1].tv : 1;

  document.getElementById("industryChart").innerHTML = rows.map(([ind, info]) => {
    const pct = Math.max(6, (info.tv / maxTv) * 100);
    const active = selectedIndustry === ind ? "active" : "";
    return `
      <div class="ind-row ${active}" onclick="toggleIndustry('${ind}')">
        <div class="ind-name" title="${ind}">${ind}</div>
        <div class="ind-bar-wrap"><div class="ind-bar" style="width:${pct.toFixed(1)}%"></div></div>
        <div class="ind-stat">${info.count} 檔 · ${info.tv.toFixed(0)} 億</div>
      </div>
    `;
  }).join("");
}

function toggleIndustry(ind) {
  selectedIndustry = (selectedIndustry === ind) ? null : ind;
  renderIndustryChart();
  renderTable();
}

function renderTable() {
  const onlyLatestRev = document.getElementById("onlyLatestRev").checked;
  const onlyNew = document.getElementById("onlyNewEntry").checked;
  const onlyTrust = document.getElementById("onlyTrustBuy").checked;
  const onlyForeign = document.getElementById("onlyForeignBuy").checked;
  const q = document.getElementById("searchBox").value.trim().toLowerCase();

  let data = (activeTab === "top20" ? TOP20_DATA : TOP30_DATA).slice();

  if (selectedIndustry) data = data.filter(x => x.Industry === selectedIndustry);
  if (onlyLatestRev) data = data.filter(x => Boolean(x.IsLatestRev));
  if (onlyNew) data = data.filter(x => Number(x.StreakDays || 0) === 1);
  if (onlyTrust) data = data.filter(x => Number(x.TrustStreak) >= 2);
  if (onlyForeign) data = data.filter(x => Number(x.ForeignStreak) >= 2);
  if (q) {
    data = data.filter(x =>
      x.Code.toLowerCase().includes(q) ||
      x.Name.toLowerCase().includes(q) ||
      x.Industry.toLowerCase().includes(q)
    );
  }

  data.sort((a, b) => {
    const va = a[sortKey], vb = b[sortKey];
    if (sortKey === "StreakDays") {
      const diff = sortAsc ? (Number(va || 0) - Number(vb || 0)) : (Number(vb || 0) - Number(va || 0));
      return diff !== 0 ? diff : Number(a.RankByValue) - Number(b.RankByValue);
    }
    if (typeof va === "number" && typeof vb === "number") return sortAsc ? va - vb : vb - va;
    return sortAsc ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
  });

  const sortBtn = document.getElementById("sortStreakBtn");
  if (sortBtn) sortBtn.classList.toggle("active", sortKey === "StreakDays");

  const tbody = document.getElementById("tableBody");
  if (!data.length) {
    tbody.innerHTML = `<tr><td colspan="7" style="text-align:center;color:var(--muted);padding:24px;">沒有符合目前篩選條件的個股</td></tr>`;
    return;
  }

  tbody.innerHTML = data.map(x => {
    const chg = Number(x.ChangePct || 0);
    const hasRawChg = x.Change !== null && x.Change !== undefined && !isNaN(Number(x.Change));
    const chgVal = hasRawChg
      ? Number(x.Change)
      : (chg !== 0 && (1 + chg / 100) !== 0 ? (Number(x.Close) - Number(x.Close) / (1 + chg / 100)) : 0);
    const chgCls = (chg > 0 || chgVal > 0) ? "up" : ((chg < 0 || chgVal < 0) ? "down" : "flat");
    const chgArrow = chgVal > 0 ? "▲ " : (chgVal < 0 ? "▼ " : "");
    const chgValStr = `${chgVal > 0 ? "+" : ""}${chgVal.toFixed(2)}`;
    const chgDisplay = `${chgArrow}${chgValStr} (${fmtPct(chg)})`;
    const fCls = x.ForeignLots > 0 ? "up" : (x.ForeignLots < 0 ? "down" : "flat");
    const tCls = x.TrustLots > 0 ? "up" : (x.TrustLots < 0 ? "down" : "flat");
    const allCls = x.TotalInstLots > 0 ? "up" : (x.TotalInstLots < 0 ? "down" : "flat");

    const rankBadge = x.RankByValue <= 30
      ? `<span class="badge b-top30">前30</span>`
      : `<span class="badge b-sub">遞補</span>`;
    const revM = x.RevYm && x.RevYm.includes("-") ? `${parseInt(x.RevYm.split("-")[1], 10)}月` : "";
    const highBadge = x.IsHistHigh
      ? (x.IsLatestRev
          ? `<span class="badge b-high-new">🔥 ${revM}創歷史新高</span>`
          : `<span class="badge b-high-base">★ ${revM}創歷史新高</span>`)
      : "";
    const rowCls = (x.IsHistHigh && x.IsLatestRev) ? ' class="row-high-new"' : "";
    const st = Number(x.StreakDays || 0);
    const streakBadge = st === 1
      ? `<span class="badge b-new">新進榜</span>`
      : (st >= 2 ? `<span class="badge b-streak-in">連 ${st} 日</span>` : "");

    let prevTvHtml = "";
    if (x.PrevTradeValueBillion !== null && x.PrevTradeValueBillion !== undefined && Number(x.PrevTradeValueBillion) > 0) {
      const pct = Number(x.TradeValueChgPct);
      const pctStr = (pct > 0 ? "+" : "") + pct.toFixed(1) + "%";
      const pctCls = pct > 0 ? "up" : (pct < 0 ? "down" : "flat");
      prevTvHtml = `<div class="sub-tv">(昨 ${Number(x.PrevTradeValueBillion).toFixed(2)} / <span class="${pctCls}">${pctStr}</span>)</div>`;
    }

    const revYmLabel = x.RevYm ? (x.RevYm.split("-")[1] ? `${parseInt(x.RevYm.split("-")[1], 10)}月` : x.RevYm) : "";
    const revBadgeHtml = x.IsLatestRev
      ? `<div class="sub-tv"><span class="badge b-rev-new">${revYmLabel}最新</span></div>`
      : (revYmLabel ? `<div class="sub-tv"><span class="badge b-rev-base">${revYmLabel}</span></div>` : "");

    return `
      <tr${rowCls}>
        <td>${x.RankByValue} ${rankBadge}</td>
        <td>
          <div class="stock-main">${x.Code} ${x.Name}${highBadge}${streakBadge}</div>
          <div class="stock-ind">${x.Industry}</div>
        </td>
        <td>
          <div class="num-main">${Number(x.Close).toFixed(2)}</div>
          <div class="sub-tv ${chgCls}">${chgDisplay}</div>
        </td>
        <td>
          <div class="num-main">${Number(x.TradeValueBillion).toFixed(2)}</div>
          ${prevTvHtml}
        </td>
        <td>
          <div class="num-main">${Number(x.RevBillion).toFixed(2)}</div>
          ${revBadgeHtml}
        </td>
        <td>
          <div class="growth-stack">
            <div><span class="inst-lbl">月</span> <span class="${x.MoM >= 0 ? 'up' : 'down'}">${fmtPct(x.MoM)}</span></div>
            <div><span class="inst-lbl">年</span> <span class="${x.YoY >= 0 ? 'up' : 'down'}">${fmtPct(x.YoY)}</span></div>
          </div>
        </td>
        <td>
          <div class="inst-stack">
            <div class="inst-row"><span class="inst-lbl">外</span><span class="${fCls}">${fmtSigned(x.ForeignLots)}</span>${fmtStreak(x.ForeignStreak)}</div>
            <div class="inst-row"><span class="inst-lbl">投</span><span class="${tCls}">${fmtSigned(x.TrustLots)}</span>${fmtStreak(x.TrustStreak)}</div>
            <div class="inst-row"><span class="inst-lbl">合</span><span class="${allCls}">${fmtSigned(x.TotalInstLots)}</span></div>
          </div>
        </td>
      </tr>
    `;
  }).join("");
}

document.querySelectorAll(".tab-btn").forEach(btn => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
    btn.classList.add("active");
    activeTab = btn.dataset.tab;
    renderTable();
  });
});
document.querySelectorAll("thead th[data-key]").forEach(th => {
  th.addEventListener("click", () => {
    const k = th.dataset.key;
    if (sortKey === k) sortAsc = !sortAsc;
    else { sortKey = k; sortAsc = (k === "RankByValue" || k === "Code"); }
    renderTable();
  });
});
document.getElementById("onlyLatestRev").addEventListener("change", renderTable);
document.getElementById("onlyNewEntry").addEventListener("change", renderTable);
document.getElementById("onlyTrustBuy").addEventListener("change", renderTable);
document.getElementById("onlyForeignBuy").addEventListener("change", renderTable);
document.getElementById("sortStreakBtn").addEventListener("click", () => {
  if (sortKey === "StreakDays") {
    sortKey = "RankByValue";
    sortAsc = true;
  } else {
    sortKey = "StreakDays";
    sortAsc = false;
  }
  renderTable();
});
document.getElementById("searchBox").addEventListener("input", renderTable);
document.getElementById("resetFilter").addEventListener("click", () => {
  selectedIndustry = null;
  sortKey = "RankByValue";
  sortAsc = true;
  document.getElementById("searchBox").value = "";
  document.getElementById("onlyLatestRev").checked = false;
  document.getElementById("onlyNewEntry").checked = false;
  document.getElementById("onlyTrustBuy").checked = false;
  document.getElementById("onlyForeignBuy").checked = false;
  renderIndustryChart();
  renderTable();
});

initDateSelector();
loadDateData(currentDate);
</script>
</body>
</html>
'@

$htmlOut = $htmlTemplate.Replace("__TRADE_DATE__", $tradeDateStr)
$htmlOut = $htmlOut.Replace("__REV_YM__", $revYmStr)
$htmlOut = $htmlOut.Replace("__TOTAL_COUNT__", $sorted.Count.ToString())
$htmlOut = $htmlOut.Replace("__HISTORY_JSON__", $historyJson)

$htmlPath = Join-Path $ReportsDir "${tradeDateStr}_台股策略儀表板.html"
$latestHtmlPath = Join-Path $ReportsDir "latest_dashboard.html"
Write-TextSafe -Path $htmlPath -Content $htmlOut -Encoding ([System.Text.Encoding]::UTF8)
Write-TextSafe -Path $latestHtmlPath -Content $htmlOut -Encoding ([System.Text.Encoding]::UTF8)

Write-Host "Done! Saved reports:"
Write-Host "  - $mdPath"
Write-Host "  - $csvPath"
Write-Host "  - $latestMdPath"
Write-Host "  - $htmlPath"
Write-Host "  - $latestHtmlPath"

# Sync dashboards to root folder (skip in GitHub Actions; workflow publishes index.html)
if ($env:GITHUB_ACTIONS -eq "true") {
    Write-TextSafe -Path (Join-Path $BaseDir "index.html") -Content $htmlOut -Encoding ([System.Text.Encoding]::UTF8)
    Write-Host "  -> Running in GitHub Actions: updated index.html"
    return
}
Write-TextSafe -Path (Join-Path $BaseDir "${tradeDateStr}_台股策略儀表板.html") -Content $htmlOut -Encoding ([System.Text.Encoding]::UTF8)
Write-TextSafe -Path (Join-Path $BaseDir "latest_dashboard.html") -Content $htmlOut -Encoding ([System.Text.Encoding]::UTF8)

# Auto-publish latest_dashboard.html to GitHub Pages (index.html)
$ghExe = "C:\Program Files\GitHub CLI\gh.exe"
if (Test-Path $ghExe) {
    try {
        $ghOwner = "evenntut-stack"
        $ghRepo = "tw-stock-dashboard"
        $bytes = [System.IO.File]::ReadAllBytes($latestHtmlPath)
        $b64 = [Convert]::ToBase64String($bytes)
        $sha = $null
        try {
            $existing = & $ghExe api "repos/$ghOwner/$ghRepo/contents/index.html" 2>$null | ConvertFrom-Json
            if ($existing.sha) { $sha = $existing.sha }
        } catch {}
        $payload = @{
            message = "Update dashboard ($tradeDateStr)"
            content = $b64
            branch  = "main"
        }
        if ($sha) { $payload.sha = $sha }
        $tmpJson = [System.IO.Path]::GetTempFileName()
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($tmpJson, ($payload | ConvertTo-Json -Compress), $utf8NoBom)
        & $ghExe api -X PUT "repos/$ghOwner/$ghRepo/contents/index.html" --input $tmpJson | Out-Null
        Remove-Item $tmpJson -Force -ErrorAction SilentlyContinue
        Write-Host "  -> Published to GitHub Pages: https://$ghOwner.github.io/$ghRepo/"
    } catch {
        Write-Warning "GitHub Pages 自動發佈失敗：$_"
    }
}
