<#
  OLX Flip: пошук комплектуючих для перепродажу.

  Що робить:
    1. Для кожної позиції з watchlist.json тягне свіжі оголошення через JSON-API olx.ua
       (розділ "Комплектуючі", потрібний підрозділ).
    2. Відкидає сміття: куплю / на запчастини / ноутбуки / збірки / "ціни в описі" тощо.
    3. Ринкова ціна = медіана цін приватних продавців за останні historyDays днів
       (скрипт пам'ятає всі побачені ціни в history.json, тому оцінка стабільна і видно тренд).
    4. Для кожного оголошення в межах бюджету рахує:
         ціна продажу   = ринок - sellBelowMedianPercent%
         прибуток       = ціна продажу - feePercent% - ціна покупки - fixedCostUah
         макс. ціна     = скільки максимум можна заплатити, щоб вийти на minProfit і minRoi
         пропозиція     = з якої ціни починати торг
    5. Ризики: підозріло дешево, магазин, новий акаунт продавця, немає фото, тривожні слова.
    6. Будує інтерактивний сайт report.html, шле сповіщення (Windows / Telegram) про нові варіанти.

  Запуск:
    .\olx-deals.ps1                       # один прохід + відкрити сайт
    .\olx-deals.ps1 -Watch -Interval 20   # перевіряти кожні 20 хв
    .\olx-deals.ps1 -NoOpen               # не відкривати браузер (для автозапуску)
    .\olx-deals.ps1 -Only "RTX"           # лише позиції, в назві яких є "RTX"
#>
param(
    [string]$Config = (Join-Path $PSScriptRoot 'watchlist.json'),
    [switch]$Watch,
    [int]$Interval = 20,
    [switch]$NoOpen,
    [string]$Only = ''
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

$SeenFile     = Join-Path $PSScriptRoot 'seen.json'
$HistoryFile  = Join-Path $PSScriptRoot 'history.json'
$ReportFile   = Join-Path $PSScriptRoot 'report.html'
$TemplateFile = Join-Path $PSScriptRoot 'report-template.html'
$MobileFile   = Join-Path $PSScriptRoot 'olx-new.html'
$NewPricesFile = Join-Path $PSScriptRoot 'newprices.json'
$NotifyFile   = Join-Path $PSScriptRoot 'notify-state.json'
$IsCloud      = $env:GITHUB_ACTIONS -eq 'true'
$Headers      = @{ 'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'; 'Accept' = 'application/json' }

$CategoryLabels = @{
    'videokarty'        = 'Відеокарти'
    'protsessory'       = 'Процесори'
    'moduli-pamyati'    = "Пам'ять"
    'zhestkie-diski'    = 'SSD'
    'materinskie-platy' = 'Материнські плати'
    'bloki-pitaniya'    = 'Блоки живлення'
}

# ---------------------------------------------------------------- утиліти

function Read-Config { Get-Content $Config -Raw -Encoding UTF8 | ConvertFrom-Json }

function Get-Median($xs) {
    $s = @($xs | Sort-Object)
    $n = $s.Count
    if ($n -eq 0) { return 0 }
    if ($n % 2) { return [double]$s[[int](($n - 1) / 2)] }
    return ([double]$s[$n / 2 - 1] + [double]$s[$n / 2]) / 2
}

function Test-AnyMatch([string]$text, $patterns) {
    foreach ($p in @($patterns)) {
        if ($p -and $text.Contains($p.ToLower())) { return $p }
    }
    return $null
}

function Get-Floor100([double]$v) { [math]::Floor($v / 100) * 100 }

function Get-Percentile($xs, [double]$p) {
    $s = @($xs | Sort-Object)
    if ($s.Count -eq 0) { return 0 }
    $pos = ($s.Count - 1) * $p / 100
    $lo = [math]::Floor($pos); $hi = [math]::Ceiling($pos)
    return [double]$s[$lo] + ([double]$s[$hi] - [double]$s[$lo]) * ($pos - $lo)
}

function ConvertTo-Iso($d) { if ($d) { ([datetime]$d).ToString('yyyy-MM-ddTHH:mm:ss') } else { $null } }

# ---------------------------------------------------------------- історія цін

function Read-History {
    # items:    позиція -> id -> [ціна, першийРаз, останнійРаз, магазин, створено]
    # medians:  позиція -> [[час, медіана], ...]
    # gone:     позиція -> [[коли зникло, скільки днів висіло, ціна], ...]  (≈ продано)
    # lastScan: позиція -> час останнього скану
    $h = @{ items = @{}; medians = @{}; gone = @{}; lastScan = @{} }
    if (-not (Test-Path $HistoryFile)) { return $h }
    try {
        $j = Get-Content $HistoryFile -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($ip in $j.items.PSObject.Properties) {
            $m = @{}
            foreach ($op in $ip.Value.PSObject.Properties) { $m[$op.Name] = @($op.Value) }
            $h.items[$ip.Name] = $m
        }
        foreach ($mp in $j.medians.PSObject.Properties) { $h.medians[$mp.Name] = @($mp.Value | ForEach-Object { , @($_) }) }
        if ($j.gone) { foreach ($gp in $j.gone.PSObject.Properties) { $h.gone[$gp.Name] = @($gp.Value | ForEach-Object { , @($_) }) } }
        if ($j.lastScan) { foreach ($lp in $j.lastScan.PSObject.Properties) { $h.lastScan[$lp.Name] = [string]$lp.Value } }
    } catch { Write-Warning "history.json пошкоджений, починаю історію заново" }
    return $h
}

function Save-History($h, $settings) {
    $cutoff = (Get-Date).AddDays(-2 * $settings.historyDays).ToString('yyyy-MM-ddTHH:mm:ss')
    foreach ($name in @($h.items.Keys)) {
        $m = $h.items[$name]
        foreach ($id in @($m.Keys)) { if ($m[$id][2] -lt $cutoff) { $m.Remove($id) } }
    }
    foreach ($name in @($h.medians.Keys)) {
        $h.medians[$name] = @($h.medians[$name] | Where-Object { $_[0] -ge $cutoff } | Select-Object -Last 400 | ForEach-Object { , @($_) })
    }
    foreach ($name in @($h.gone.Keys)) {
        $h.gone[$name] = @($h.gone[$name] | Where-Object { $_[0] -ge $cutoff } | Select-Object -Last 500 | ForEach-Object { , @($_) })
    }
    $json = $h | ConvertTo-Json -Depth 5 -Compress
    [IO.File]::WriteAllText($HistoryFile, $json, (New-Object Text.UTF8Encoding $false))
}

# ---------------------------------------------------------------- OLX

# Завантаження однієї позиції (виконується паралельно в окремих потоках).
$FetchScript = {
    param([string]$Query, $Cat, [int]$MaxPages, [int]$DelayMs, $Headers)
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $all = New-Object System.Collections.ArrayList
    $errors = @()
    $q = [uri]::EscapeDataString($Query)
    for ($page = 0; $page -lt $MaxPages; $page++) {
        $url = "https://www.olx.ua/api/v1/offers/?offset=$($page * 50)&limit=50&query=$q&sort_by=created_at:desc"
        if ($Cat) { $url += "&category_id=$Cat" }
        $r = $null
        for ($try = 1; $try -le 4 -and -not $r; $try++) {
            try { $r = Invoke-RestMethod -Uri $url -Headers $Headers -TimeoutSec 30 }
            catch {
                $m = $_.Exception.Message
                if ($try -eq 4) { $errors += "сторінка $page`: $m" }
                elseif ($m -match '429|403|Too Many') { Start-Sleep -Seconds (8 * $try) }   # OLX просить пригальмувати
                else { Start-Sleep -Seconds (2 * $try) }
            }
        }
        if (-not $r -or -not $r.data -or $r.data.Count -eq 0) { break }
        [void]$all.AddRange(@($r.data))
        if (-not $r.links.next) { break }
        Start-Sleep -Milliseconds $DelayMs
    }
    [pscustomobject]@{ Data = $all.ToArray(); Errors = $errors }
}

function Get-AllOffers($items, $settings) {
    $parallel = if ($settings.parallelRequests) { [int]$settings.parallelRequests } else { 4 }
    $delayMs = [int]($settings.delaySeconds * 1000)
    $pool = [runspacefactory]::CreateRunspacePool(1, [math]::Max(1, $parallel))
    $pool.Open()
    $jobs = @()
    foreach ($item in $items) {
        $cat = if ($item.categoryId) { $item.categoryId } else { $settings.categoryId }
        $ps = [powershell]::Create().AddScript($FetchScript).AddArgument($item.query).AddArgument($cat).
            AddArgument([int]$settings.maxPages).AddArgument($delayMs).AddArgument($Headers)
        $ps.RunspacePool = $pool
        $jobs += [pscustomobject]@{ Name = $item.name; PS = $ps; Handle = $ps.BeginInvoke() }
    }
    $out = @{}
    $done = 0
    foreach ($j in $jobs) {
        $res = $j.PS.EndInvoke($j.Handle)
        $j.PS.Dispose()
        $done++
        Write-Progress -Activity 'Завантаження OLX' -Status "$done / $($jobs.Count): $($j.Name)" -PercentComplete ($done * 100 / $jobs.Count)
        $r = @($res)[0]
        foreach ($e in @($r.Errors)) { if ($e) { Write-Warning "  $($j.Name): $e" } }
        $out[$j.Name] = @($r.Data)
    }
    Write-Progress -Activity 'Завантаження OLX' -Completed
    $pool.Close(); $pool.Dispose()
    return $out
}

function Convert-Offer($o, $settings) {
    $priceParam = $o.params | Where-Object { $_.key -eq 'price' } | Select-Object -First 1
    if (-not $priceParam -or -not $priceParam.value -or -not $priceParam.value.value) { return $null }
    $pv = $priceParam.value
    $price = [double]$pv.value
    switch ($pv.currency) {
        'UAH' { }
        'USD' { $price = $price * $settings.usdRate }
        'EUR' { $price = $price * $settings.eurRate }
        default { return $null }
    }
    $photo = $null
    $photoCount = 0
    if ($o.photos) {
        $photoCount = @($o.photos).Count
        if ($photoCount -gt 0) { $photo = $o.photos[0].link -replace '\{width\}', '400' -replace '\{height\}', '300' }
    }
    $sellerDays = $null
    if ($o.user.created) { $sellerDays = [int]((Get-Date) - [datetime]$o.user.created).TotalDays }
    [pscustomobject]@{
        Id          = [string]$o.id
        Title       = ([string]$o.title -replace '\s+', ' ').Trim()
        Description = [string]$o.description
        Price       = [math]::Round($price)
        PriceLabel  = $pv.label
        Negotiable  = [bool]$pv.negotiable
        PrevPrice   = $pv.previous_value
        State       = ($o.params | Where-Object { $_.key -eq 'state' } | Select-Object -First 1).value.label
        Subcategory = ($o.params | Where-Object { $_.key -eq 'subcategory' } | Select-Object -First 1).value.key
        City        = $o.location.city.name
        Region      = $o.location.region.name
        Url         = $o.url
        Photo       = $photo
        PhotoCount  = $photoCount
        Created     = [datetime]$o.created_time
        Business    = [bool]$o.business
        Delivery    = [bool]$o.contact.courier
        SellerDays  = $sellerDays
        SellerName  = $o.user.name
    }
}

function Test-Relevant($c, $item, $settings) {
    $title = $c.Title.ToLower()
    foreach ($m in @($item.mustContain)) { if ($m -and -not $title.Contains($m.ToLower())) { return $false } }
    if ($item.mustMatch -and $title -notmatch $item.mustMatch) { return $false }
    if ($item.excludeMatch -and $title -match $item.excludeMatch) { return $false }
    if ($item.subcategory -and $c.Subcategory -and $c.Subcategory -ne $item.subcategory) { return $false }
    if (Test-AnyMatch $title $settings.titleExclude) { return $false }
    if ($item.subcategory -and $settings.subcategoryExclude.($item.subcategory)) {
        if (Test-AnyMatch $title $settings.subcategoryExclude.($item.subcategory)) { return $false }
    }
    if (Test-AnyMatch $title $item.exclude) { return $false }
    if ($item.subcategory -and $settings.subcategoryExcludeMatch.($item.subcategory)) {
        if ($title -match $settings.subcategoryExcludeMatch.($item.subcategory)) { return $false }
    }
    if ($item.minPrice -and $c.Price -lt $item.minPrice) { return $false }
    if ($settings.onlyRegion -and $c.Region -notlike "*$($settings.onlyRegion)*") { return $false }
    return $true
}

function Get-Liquidity([int]$n) {
    if ($n -ge 40) { 'висока' } elseif ($n -ge 15) { 'середня' } else { 'низька' }
}

# ---------------------------------------------------------------- аналіз позиції

function Find-Deals($item, $raw, $settings, $seen, $history, $newPrice) {
    $rs = $settings.resale
    $now = Get-Date
    $nowIso = ConvertTo-Iso $now
    $feedHours = if ($settings.feedHours) { $settings.feedHours } else { 48 }

    $offers = @{}
    foreach ($o in $raw) {
        if ($offers.ContainsKey([string]$o.id)) { continue }
        $c = Convert-Offer $o $settings
        if ($c -and (Test-Relevant $c $item $settings)) { $offers[$c.Id] = $c }
    }
    $list = @($offers.Values)

    # --- оновлюємо історію: [ціна, першийРаз, останнійРаз, магазин]; запам'ятовуємо знижки цін
    if (-not $history.items.ContainsKey($item.name)) { $history.items[$item.name] = @{} }
    $hist = $history.items[$item.name]

    # --- що зникло з OLX з минулого скану (≈ продано). Рахуємо лише якщо скан охопив усі оголошення
    #     по запиту (менше ніж maxPages*50), інакше старі просто "випали" за межі сторінок.
    if (-not $history.gone.ContainsKey($item.name)) { $history.gone[$item.name] = @() }
    $prevScan = $history.lastScan[$item.name]
    $fullCoverage = @($raw).Count -lt ($settings.maxPages * 50)
    if ($prevScan -and $fullCoverage -and @($raw).Count -gt 0) {
        $present = @{}; foreach ($o in $raw) { $present[[string]$o.id] = 1 }
        foreach ($id in @($hist.Keys)) {
            $e = $hist[$id]
            if ($e[2] -eq $prevScan -and -not $present.ContainsKey($id)) {
                $born = if ($e.Count -ge 5 -and $e[4]) { [datetime]$e[4] } else { [datetime]$e[1] }
                $days = [math]::Round(($now - $born).TotalDays, 1)
                if ($e[3] -eq 0) { $history.gone[$item.name] = @($history.gone[$item.name]) + , @($nowIso, $days, $e[0]) }
                $hist.Remove($id)
            }
        }
    }
    $history.lastScan[$item.name] = $nowIso

    $drops = @{}
    foreach ($c in $list) {
        $first = $nowIso
        if ($hist.ContainsKey($c.Id)) {
            $first = $hist[$c.Id][1]
            $oldPrice = [double]$hist[$c.Id][0]
            if ($oldPrice -gt 0 -and $c.Price -le $oldPrice * 0.97) { $drops[$c.Id] = [math]::Round($oldPrice) }
        }
        $hist[$c.Id] = @($c.Price, $first, $nowIso, [int]$c.Business, (ConvertTo-Iso $c.Created))
    }

    # --- швидкість продажу за останні historyDays днів
    $goneRecent = @($history.gone[$item.name] | Where-Object { $_[0] -ge (ConvertTo-Iso $now.AddDays(-$settings.historyDays)) })
    $sellDays = $null; $perWeek = $null
    $firstGone = @($history.gone[$item.name] | Select-Object -First 1)
    if ($goneRecent.Count -ge 3) {
        $sellDays = [math]::Round((Get-Median ($goneRecent | ForEach-Object { [double]$_[1] })), 1)
        $span = [math]::Max(1, [math]::Min($settings.historyDays, ($now - [datetime]$firstGone[0][0]).TotalDays + 1))
        $perWeek = [math]::Round($goneRecent.Count * 7 / $span)
    }

    # --- ринкова ціна: приватні продавці за останні historyDays днів, без викидів
    $since = ConvertTo-Iso ($now.AddDays(-$settings.historyDays))
    $marketPrices = @($hist.Values | Where-Object { $_[3] -eq 0 -and $_[2] -ge $since } | ForEach-Object { [double]$_[0] })
    if ($marketPrices.Count -lt $settings.minSampleSize) {
        $marketPrices = @($hist.Values | Where-Object { $_[2] -ge $since } | ForEach-Object { [double]$_[0] })
    }
    $rough = Get-Median $marketPrices
    if ($rough -gt 0) {
        # Відкидаємо "ціни-приманки" (у 2+ рази нижче) і завищені (у 2+ рази вище) — вони зсувають ринок.
        $trimmed = @($marketPrices | Where-Object { $_ -ge $rough * 0.45 -and $_ -le $rough * 2.2 })
        if ($trimmed.Count -ge $settings.minSampleSize) { $marketPrices = $trimmed }
    }
    $median = Get-Median $marketPrices
    $sampleSize = $marketPrices.Count

    # --- тренд: поточна медіана проти медіани ~7 днів тому
    if (-not $history.medians.ContainsKey($item.name)) { $history.medians[$item.name] = @() }
    $trend = $null
    $weekAgo = ConvertTo-Iso ($now.AddDays(-6))
    $old = @($history.medians[$item.name] | Where-Object { $_[0] -le $weekAgo } | Select-Object -Last 1)
    if (-not $old.Count) { $old = @($history.medians[$item.name] | Where-Object { $_[0] -le (ConvertTo-Iso $now.AddHours(-20)) } | Select-Object -First 1) }
    if ($old.Count -and $old[0][1] -gt 0 -and $median -gt 0) { $trend = [math]::Round(($median / $old[0][1] - 1) * 100) }
    if ($median -gt 0) { $history.medians[$item.name] = @($history.medians[$item.name]) + , @($nowIso, [math]::Round($median)) }

    # Реалістична ціна продажу: медіана — це скільки ПРОСЯТЬ, а продають дешевше.
    # Беремо меншу з (медіана - sellBelow%) і salePercentile-го перцентиля цін.
    $sale = $median * (1 - $rs.sellBelowMedianPercent / 100)
    if ($rs.salePercentile -and $marketPrices.Count -ge $settings.minSampleSize) {
        $sale = [math]::Min($sale, (Get-Percentile $marketPrices $rs.salePercentile))
    }
    # Стеля: б/у не продасться дорожче за newPrice.maxShare (80%) від ціни нового в магазинах.
    $newCap = $null
    if ($newPrice -gt 0) {
        $share = if ($settings.newPrice.maxShare) { $settings.newPrice.maxShare } else { 0.8 }
        $newCap = $newPrice * $share
        if ($sale -gt $newCap) { $sale = $newCap }
    }
    $net = $sale * (1 - $rs.feePercent / 100) - $rs.fixedCostUah
    $maxBuy = Get-Floor100 ([math]::Min($net / (1 + $rs.minRoiPercent / 100), $net - $rs.minProfitUah))
    $liq = Get-Liquidity $sampleSize
    # Скільки днів чекати продажу: з реальних даних, а поки їх мало — оцінка за кількістю оголошень.
    $daysToSell = if ($null -ne $sellDays) { [math]::Max(1, $sellDays) } elseif ($liq -eq 'висока') { 5 } elseif ($liq -eq 'середня') { 9 } else { 18 }

    $deals = @()
    if ($sampleSize -ge $settings.minSampleSize -and $median -gt 0) {
        foreach ($c in $list) {
            if ($settings.maxBuyPrice -and $c.Price -gt $settings.maxBuyPrice) { continue }
            $profit = [math]::Round($net - $c.Price)
            $discount = [math]::Round((1 - $c.Price / $median) * 100)
            $isDeal = ($discount -ge $settings.discountPercent) -or ($profit -ge $rs.minProfitUah)
            # Не вигідні теж беремо, якщо оголошення свіже: вони потрібні для стрічки "Нові оголошення".
            $isFresh = $c.Created -ge $now.AddHours(-$feedHours)
            if (-not $isDeal -and -not $isFresh) { continue }
            # Показуємо лише прибуткові: на чому не заробити — того немає ні на сайті, ні на телефоні.
            $minShow = if ($null -ne $settings.minShowProfitUah) { [double]$settings.minShowProfitUah } else { 1 }
            if ($profit -lt $minShow) { continue }

            $warn = @()
            $w = Test-AnyMatch (($c.Title + ' ' + $c.Description).ToLower()) $settings.descriptionWarn
            if ($w) { $warn += "'$w'" }
            if ($c.Price -lt $median * $settings.suspiciousBelowPercent / 100) { $warn += 'підозріло дешево' }
            if ($c.Business) { $warn += 'магазин' }
            if ($null -ne $c.SellerDays -and $c.SellerDays -lt $settings.newSellerDays) { $warn += "новий акаунт ($($c.SellerDays) дн.)" }
            if ($c.PhotoCount -eq 0) { $warn += 'немає фото' }
            if ($newPrice -gt 0 -and $c.Price -ge $newPrice * 0.9) { $warn += "майже ціна нового ($(Format-Uah $newPrice))" }

            $roi = [math]::Round($profit / [math]::Max($c.Price, 1) * 100)
            $isFlip = $isDeal -and ($profit -ge $rs.minProfitUah) -and ($roi -ge $rs.minRoiPercent) -and
                      ($sampleSize -ge $rs.minListings) -and ($warn.Count -eq 0)
            $offer = Get-Floor100 ([math]::Min($c.Price * 0.93, [math]::Max($maxBuy, $c.Price * 0.85)))

            $deals += [pscustomobject]@{
                id = $c.Id; title = $c.Title; url = $c.Url; photo = $c.Photo; photos = $c.PhotoCount
                price = $c.Price; priceLabel = $c.PriceLabel; negotiable = $c.Negotiable; prevPrice = $c.PrevPrice
                city = $c.City; region = $c.Region; state = $c.State; created = (ConvertTo-Iso $c.Created)
                delivery = $c.Delivery; business = $c.Business; sellerDays = $c.SellerDays
                median = [math]::Round($median); sale = [math]::Round($sale / 50) * 50; profit = $profit; roi = $roi; discount = $discount
                offer = $offer; isFlip = $isFlip; isDeal = $isDeal; isNew = -not $seen.ContainsKey($c.Id)
                droppedFrom = $(if ($drops.ContainsKey($c.Id)) { $drops[$c.Id] } else { $null })
                # Рейтинг: скільки гривень прибутку на день, поки гроші заморожені в товарі (+2 дні на покупку/доставку).
                perDay = [math]::Round($profit / ($daysToSell + 2))
                daysToSell = $daysToSell
                newPrice = $(if ($newPrice -gt 0) { [math]::Round($newPrice) } else { $null })
                warnings = ($warn -join '; '); item = $item.name
            }
        }
    }

    [pscustomobject]@{
        name      = $item.name
        category  = $(if ($CategoryLabels[$item.subcategory]) { $CategoryLabels[$item.subcategory] } else { 'Інше' })
        median    = [math]::Round($median)
        sale      = [math]::Round($sale / 50) * 50
        maxBuy    = $maxBuy
        listings  = $sampleSize
        current   = $list.Count
        liquidity = $liq
        trend     = $trend
        sellDays  = $sellDays
        perWeek   = $perWeek
        newPrice  = $(if ($newPrice -gt 0) { [math]::Round($newPrice) } else { $null })
        capped    = [bool]($newCap -and $sale -ge $newCap - 1)
        daysToSell = $daysToSell
        deals     = @($deals | Sort-Object @{ e = 'isFlip'; Descending = $true }, @{ e = 'perDay'; Descending = $true })
    }
}

# ---------------------------------------------------------------- ціна нового (Hotline)

# Ціна нового товару — стеля для б/у: якщо б/у коштує майже як нове, його не куплять.
# Беремо мінімальні ціни магазинів з пошуку Hotline і зберігаємо в newprices.json (оновлюємо раз на добу).
function Get-HotlinePrice($item, $settings) {
    $q = if ($item.newQuery) { $item.newQuery } else { $item.query }
    $url = 'https://hotline.ua/sr/?q=' + [uri]::EscapeDataString($q)
    $hdr = @{ 'User-Agent' = $Headers['User-Agent']; 'Accept' = 'text/html'; 'Accept-Language' = 'uk-UA,uk;q=0.9' }
    $html = (Invoke-WebRequest -Uri $url -Headers $hdr -UseBasicParsing -TimeoutSec 30).Content
    $prices = @()
    foreach ($m in [regex]::Matches($html, 'title:"((?:[^"\\]|\\.){4,200})"(?:(?!title:").){0,6000}?minPrice:(\d{3,6})')) {
        $title = [regex]::Unescape($m.Groups[1].Value).ToLower()
        if ($title -match 'ноутбук|комп.ютер|компьютер|моноблок|системн|\bпк\b|laptop|монітор|монитор|кабел|кулер|радіатор|адаптер') { continue }
        $c = [pscustomobject]@{ Title = $title; Price = [double]$m.Groups[2].Value; Subcategory = $null; Region = '' }
        if (-not (Test-Relevant $c $item $settings)) { continue }
        $prices += $c.Price
        if ($prices.Count -ge 15) { break }
    }
    if ($prices.Count -lt 2) { return $null }
    # Нижній квартиль: найдешевші реальні пропозиції, без випадкових "акцій" на 1 шт.
    [math]::Round((Get-Percentile $prices 25))
}

function Update-NewPrices($items, $settings) {
    $np = @{}
    if (Test-Path $NewPricesFile) {
        try { (Get-Content $NewPricesFile -Raw -Encoding UTF8 | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $np[$_.Name] = @($_.Value) } } catch {}
    }
    if ($settings.newPrice -and $settings.newPrice.enabled -eq $false) { return $np }
    $maxPerScan = if ($settings.newPrice.maxPerScan) { [int]$settings.newPrice.maxPerScan } else { 12 }
    $stale = (Get-Date).AddHours(-24).ToString('yyyy-MM-ddTHH:mm:ss')
    # Оновлюємо найстаріші записи, не більше maxPerScan за скан — щоб не навантажувати Hotline.
    $todo = @($items | Sort-Object { if ($np.ContainsKey($_.name)) { $np[$_.name][0] } else { '' } } |
        Where-Object { -not $np.ContainsKey($_.name) -or $np[$_.name][0] -lt $stale } | Select-Object -First $maxPerScan)
    $fails = 0
    foreach ($it in $todo) {
        try {
            $p = Get-HotlinePrice $it $settings
            $np[$it.name] = @((ConvertTo-Iso (Get-Date)), $(if ($p) { $p } else { 0 }))
        } catch {
            $fails++
            if ($fails -ge 3) { Write-Warning "Hotline не відповідає, ціни нового оновлю наступного разу"; break }
        }
        Start-Sleep -Milliseconds 1500
    }
    [IO.File]::WriteAllText($NewPricesFile, ($np | ConvertTo-Json -Compress), (New-Object Text.UTF8Encoding $false))
    $np
}

# ---------------------------------------------------------------- розбір ПК на запчастини

function Get-PartDefs($cfgItems, $results) {
    $byName = @{}; foreach ($r in $results) { $byName[$r.name] = $r }
    $defs = @()
    foreach ($it in $cfgItems) {
        if ($it.subcategory -ne 'videokarty' -and $it.subcategory -ne 'protsessory') { continue }
        $r = $byName[$it.name]
        if (-not $r -or $r.median -le 0 -or $r.listings -lt 6) { continue }
        $tok = [regex]::Match($it.name, '\d{3,5}').Value
        if (-not $tok) { continue }
        $defs += [pscustomobject]@{
            Kind = $(if ($it.subcategory -eq 'videokarty') { 'gpu' } else { 'cpu' })
            Token = $tok; Item = $it; Result = $r
        }
    }
    $defs
}

function Find-Part([string]$text, $defs, [string]$kind) {
    $best = $null
    foreach ($d in ($defs | Where-Object { $_.Kind -eq $kind })) {
        foreach ($m in [regex]::Matches($text, "(?<!\d)$($d.Token)(?!\d)")) {
            $from = [math]::Max(0, $m.Index - 16)
            $w = $text.Substring($from, [math]::Min(34, $text.Length - $from))
            if ($w -notmatch $d.Item.mustMatch) { continue }
            if ($d.Item.excludeMatch -and $w -match $d.Item.excludeMatch) { continue }
            if ($kind -eq 'cpu' -and $w -match 'ddr|mhz|мгц|мгц|гц') { continue }
            if ($kind -eq 'cpu' -and $w -notmatch 'ryzen|райзен|core|i[3579]|intel|amd|проц') { continue }
            # Номер моделі рахуємо відеокартою лише поруч з "rtx/gtx/rx/..." (інакше "OptiPlex 3060" стає RTX 3060).
            if ($kind -eq 'gpu' -and $w -notmatch 'rx|gtx|rtx|radeon|geforce|nvidia|відео|видео') { continue }
            if (Test-AnyMatch $w $d.Item.exclude) { continue }
            if (-not $best -or $d.Result.sale -gt $best.Result.sale) { $best = $d }
            break
        }
    }
    $best
}

function Find-PartOut($rawPcs, $cfgItems, $results, $settings, $seen) {
    $po = $settings.partOut
    if (-not $po -or $po.enabled -eq $false) { return @() }
    $rs = $settings.resale
    $budget = if ($po.maxBuyPrice) { $po.maxBuyPrice } else { $settings.maxBuyPrice }
    $defs = Get-PartDefs $cfgItems $results
    $out = @(); $taken = @{}
    foreach ($o in $rawPcs) {
        $id = [string]$o.id
        if ($taken.ContainsKey($id)) { continue }
        $taken[$id] = 1
        $c = Convert-Offer $o $settings
        if (-not $c -or $c.Price -lt 1500) { continue }
        if ($budget -and $c.Price -gt $budget) { continue }
        $title = $c.Title.ToLower()
        if (Test-AnyMatch $title $po.titleExclude) { continue }
        $desc = $c.Description.ToLower()
        $all = "$title $desc"
        # Офісні ПК і майнінгові карти без відеовиходів — не те, що можна вигідно розібрати.
        if ($all -match 'optiplex|thinkcentre|prodesk|elitedesk|vostro|p10[246]-\d|p10[246]\b|cmp\s*\d') { continue }
        if ($all -match 'без\s+(відео|видео|gpu)|відеокарт\w*\s+не\s+(входить|продається)|видеокарт\w*\s+не\s+(входит|продается)') { continue }

        # Магазини продають нові збірки за ринком і перелічують в описі десятки конфігурацій — пропускаємо.
        if ($c.Business) { continue }
        # Деталі беремо лише з назви: в описах часто "можна поставити 3070", "аналог 1080 Ti" тощо.
        # (allowDescription: true у partOut дозволяє шукати і в описі — більше знахідок, але більше шуму.)
        $gpu = Find-Part $title $defs 'gpu'; $gpuSrc = 'назва'
        if (-not $gpu -and $po.allowDescription) { $gpu = Find-Part $desc $defs 'gpu'; $gpuSrc = 'опис' }
        if (-not $gpu) { continue }   # без відеокарти розбір рідко окупається
        $cpu = Find-Part $title $defs 'cpu'; $cpuSrc = 'назва'
        if (-not $cpu -and $po.allowDescription) { $cpu = Find-Part $desc $defs 'cpu'; $cpuSrc = 'опис' }

        $parts = @([pscustomobject]@{ name = $gpu.Item.name; value = $gpu.Result.sale; src = $gpuSrc })
        $partsSale = [double]$gpu.Result.sale
        $nParts = 2
        $days = $gpu.Result.daysToSell
        if ($cpu) {
            $parts += [pscustomobject]@{ name = $cpu.Item.name; value = $cpu.Result.sale; src = $cpuSrc }
            $partsSale += $cpu.Result.sale; $nParts++
            $days = [math]::Max($days, $cpu.Result.daysToSell)
        }
        # Оперативна пам'ять зараз дорога — якщо в назві є обсяг DDR4, оцінюємо її за ринком.
        $ramRx = '(?<!\d)(16|32)\s*(gb|гб|g)\b[^,/|+;]{0,14}(ddr\s*4|ram|озу|озп|оперативн)|(ddr\s*4|ram|озу|озп|оперативн)[^,/|+;]{0,14}(?<!\d)(16|32)\s*(gb|гб|g)\b'
        $ramMatch = [regex]::Match($title, $ramRx)
        if ($ramMatch.Success -and $ramMatch.Value -notmatch 'ddr\s*3|ddr\s*5') {
            $gb = if ($ramMatch.Value -match '32') { 32 } else { 16 }
            $ramRes = $results | Where-Object { $_.name -like "DDR4 $gb*" } | Select-Object -First 1
            if ($ramRes -and $ramRes.sale -gt 0) {
                $parts += [pscustomobject]@{ name = $ramRes.name; value = $ramRes.sale; src = 'назва' }
                $partsSale += $ramRes.sale; $nParts++
            }
        }
        $rest = [double]$po.restValueUah
        $net = $partsSale * (1 - $rs.feePercent / 100) + $rest * $po.restSaleFactor - $nParts * $rs.fixedCostUah - $po.workCostUah
        $profit = [math]::Round($net - $c.Price)
        if ($profit -lt $rs.minProfitUah) { continue }
        $roi = [math]::Round($profit / $c.Price * 100)

        $warn = @()
        $w = Test-AnyMatch $all $settings.descriptionWarn
        if ($w) { $warn += "'$w'" }
        if ($c.Business) { $warn += 'магазин' }
        if ($null -ne $c.SellerDays -and $c.SellerDays -lt $settings.newSellerDays) { $warn += "новий акаунт ($($c.SellerDays) дн.)" }
        if ($gpuSrc -eq 'опис') { $warn += 'відеокарту знайдено лише в описі — перевірте' }
        if ($c.Price -lt $partsSale * 0.3) { $warn += 'підозріло дешево' }
        $isFlip = ($profit -ge $po.minProfitUah) -and ($roi -ge $rs.minRoiPercent) -and ($warn.Count -eq 0)

        $out += [pscustomobject]@{
            kind = 'pc'; id = $c.Id; title = $c.Title; url = $c.Url; photo = $c.Photo
            price = $c.Price; priceLabel = $c.PriceLabel; negotiable = $c.Negotiable; city = $c.City; state = $c.State
            created = (ConvertTo-Iso $c.Created); delivery = $c.Delivery; sellerDays = $c.SellerDays
            parts = $parts; rest = [math]::Round($rest * $po.restSaleFactor); partsValue = [math]::Round($net + $po.workCostUah)
            profit = $profit; roi = $roi; perDay = [math]::Round($profit / ($days + 4)); daysToSell = $days
            offer = Get-Floor100 ($c.Price * 0.9); isFlip = $isFlip; isNew = -not $seen.ContainsKey($c.Id)
            warnings = ($warn -join '; '); item = 'Розбір ПК'; median = [math]::Round($partsSale); sale = [math]::Round($net)
            droppedFrom = $null
        }
    }
    @($out | Sort-Object @{ e = 'isFlip'; Descending = $true }, @{ e = 'perDay'; Descending = $true })
}

# ---------------------------------------------------------------- вивід

function Write-Report($results, $settings, $pcs) {
    $rs = $settings.resale
    $data = [pscustomobject]@{
        generated = ConvertTo-Iso (Get-Date)
        settings  = [pscustomobject]@{
            maxBuyPrice = $settings.maxBuyPrice; minProfit = $rs.minProfitUah; minRoi = $rs.minRoiPercent
            sellBelow = $rs.sellBelowMedianPercent; fee = $rs.feePercent; fixedCost = $rs.fixedCostUah
            historyDays = $settings.historyDays
            hotProfit = $(if ($settings.notify.hotMinProfit) { $settings.notify.hotMinProfit } else { 1500 })
            hotPerDay = $(if ($settings.notify.hotMinPerDay) { $settings.notify.hotMinPerDay } else { 300 })
            feedHours = $(if ($settings.feedHours) { $settings.feedHours } else { 48 })
            refreshMinutes = $(if ($settings.autoRefreshMinutes) { $settings.autoRefreshMinutes } else { 20 })
        }
        items     = @($results)
        partOut   = @($pcs)
    }
    $json = ($data | ConvertTo-Json -Depth 6 -Compress) -replace '</', '<\/'
    $tpl = [IO.File]::ReadAllText($TemplateFile, [Text.Encoding]::UTF8)
    $html = $tpl.Replace('/*__DATA__*/null', $json)
    [IO.File]::WriteAllText($ReportFile, $html, (New-Object Text.UTF8Encoding $true))
}

# ---------------------------------------------------------------- мобільна сторінка (без JS, відкривається на будь-якому телефоні)

function ConvertTo-HtmlSafe([string]$s) { [System.Net.WebUtility]::HtmlEncode($s) }
function Format-Uah($v) { ('{0:N0}' -f [double]$v) -replace ',', ' ' -replace ([char]0xA0), ' ' }

function Format-Posted([string]$iso) {
    $d = [datetime]$iso
    $today = (Get-Date).Date
    if ($d -ge $today) { return 'сьогодні ' + $d.ToString('HH:mm') }
    if ($d -ge $today.AddDays(-1)) { return 'вчора ' + $d.ToString('HH:mm') }
    return $d.ToString('dd.MM HH:mm')
}

function Write-MobilePage($feed, $newIds, $settings, $pcFlips, $allFlips) {
    $hours = $settings.feedHours
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append(@"
<!doctype html><html lang="uk"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>OLX: нові оголошення</title>
<style>
:root{color-scheme:dark;--bg:#0b0d12;--card:#151922;--card2:#1b2029;--line:#262c38;--txt:#e7eaf0;--mut:#7d8799;--g:#3ddc84;--g2:#22c55e;--warn:#f5a524;--red:#ff6b6b;--violet:#a78bfa}
*{box-sizing:border-box}
body{font-family:-apple-system,"Segoe UI",Roboto,sans-serif;margin:0;color:var(--txt);-webkit-font-smoothing:antialiased;
 background:radial-gradient(600px 300px at 0% -10%,rgba(61,220,132,.12),transparent 60%),radial-gradient(500px 260px at 100% 0%,rgba(122,162,255,.10),transparent 60%),var(--bg);background-attachment:fixed;min-height:100vh}
.w{max-width:640px;margin:0 auto;padding:16px 12px 40px}
h1{font-size:22px;margin:4px 0 6px;font-weight:800;letter-spacing:-.02em;background:linear-gradient(90deg,#fff,#c8f7dc 50%,var(--g));-webkit-background-clip:text;background-clip:text;color:transparent}
.sub{color:var(--mut);font-size:13px;margin-bottom:14px;line-height:1.5}
h2{font-size:15px;margin:22px 0 10px;color:var(--txt);letter-spacing:-.01em}
.c{display:flex;gap:12px;background:var(--card);border:1px solid var(--line);border-radius:16px;padding:10px;margin-bottom:10px;text-decoration:none;color:inherit;transition:transform .15s}
.c:active{transform:scale(.985)}
.c.f{border-color:rgba(61,220,132,.55);box-shadow:0 0 0 1px rgba(61,220,132,.2),0 8px 24px rgba(34,197,94,.08)}
.c img{width:100px;height:100px;object-fit:cover;border-radius:12px;background:#0f1218;flex:none}
.b{min-width:0;display:flex;flex-direction:column;gap:3px}
.i{font-size:10.5px;text-transform:uppercase;color:var(--violet);letter-spacing:.07em;font-weight:700}
.t{font-size:14px;font-weight:600;line-height:1.3;overflow:hidden;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical}
.p{font-size:19px;font-weight:800;letter-spacing:-.02em}
.g{color:var(--g);font-weight:700;font-size:12.5px} .r{color:var(--red);font-weight:700;font-size:12.5px}
.m{color:var(--mut);font-size:12px} .x{color:var(--warn);font-size:12px}
.n{background:var(--blue,#7aa2ff);color:#0b1020;border-radius:999px;padding:1px 7px;font-size:10px;font-weight:800;margin-left:5px}
.rb{display:inline-block;border-radius:999px;padding:2px 9px;font-size:11px;font-weight:800;letter-spacing:.03em;width:fit-content}
.rb.top{background:linear-gradient(90deg,#ff9f43,#ff5e57);color:#1a0700} .rb.good{background:var(--g2);color:#04110a} .rb.meh{background:var(--card2);color:var(--mut);border:1px solid var(--line)}
.c.top{border-color:rgba(255,140,70,.55);box-shadow:0 0 0 1px rgba(255,140,70,.2)}
.bs{font-size:13px;color:var(--mut)} .bs b{color:var(--txt);font-size:15px}
.e{font-size:20px;font-weight:900;color:var(--g);letter-spacing:-.02em} .e.low{font-size:16px;color:var(--mut)}
.hero{padding:14px;border-radius:16px;border:1px solid rgba(61,220,132,.3);background:linear-gradient(135deg,rgba(61,220,132,.14),transparent 70%),var(--card);margin-bottom:8px}
.hero .big{font-size:18px;font-weight:800} .hero .big em{font-style:normal;color:var(--g)}
details.rest summary{cursor:pointer;color:var(--mut);font-size:14px;font-weight:700;padding:10px 0;list-style:none}
details.rest summary::-webkit-details-marker{display:none}
</style></head><body><div class="w">
<h1>⚡ OLX: що купувати</h1>
<div class="sub">Оновлено $((Get-Date).ToString('dd.MM HH:mm')). Натисніть картку, щоб відкрити оголошення.<br>
<a href="./" style="color:#7aa2ff;font-weight:700">🔄 Сканувати зараз / повний сайт →</a></div>
"@)
    $hotP = if ($settings.notify.hotMinProfit) { $settings.notify.hotMinProfit } else { 1500 }
    $hotD = if ($settings.notify.hotMinPerDay) { $settings.notify.hotMinPerDay } else { 300 }
    # Як і на сайті: усі вигідні, що зараз у продажу (не лише за останні години).
    $buy = @($allFlips | Sort-Object perDay -Descending)
    $pcs = @($pcFlips | Select-Object -First 10)
    $rest = @($feed | Where-Object { -not $_.isFlip })
    $all = @($buy) + @($pcs)
    if ($all.Count) {
        $best = $all | Sort-Object perDay -Descending | Select-Object -First 1
        [void]$sb.Append("<div class='hero'><div class='big'>Варто купити: <em>$($all.Count)</em></div><div class='bs'>Найкраще: <b>$(ConvertTo-HtmlSafe $best.item)</b> за $(Format-Uah $best.price) → <span style='color:var(--g);font-weight:800'>+$(Format-Uah $best.profit) грн</span></div></div>")
    } else {
        [void]$sb.Append("<div class='hero'><div class='big'>Зараз нічого вигідного немає 🤷</div><div class='bs'>Щойно з'явиться — прийде в Telegram.</div></div>")
    }

    $cardHtml = {
        param($d)
        $isTop = $d.isFlip -and $d.profit -ge $hotP -and $d.perDay -ge $hotD
        $t = if ($isTop) { 'top' } elseif ($d.isFlip) { 'good' } else { 'meh' }
        $label = @{ top = '🔥 ТОП'; good = '✅ ВИГІДНО'; meh = 'мало прибутку' }[$t]
        $img = if ($d.photo) { "<img src='$(ConvertTo-HtmlSafe $d.photo)' loading='lazy' alt=''>" } else { "<img alt=''>" }
        $new = if ($newIds.ContainsKey($d.id)) { "<span class='n'>НОВЕ</span>" } else { '' }
        $warn = if ($d.warnings) { "<div class='x'>⚠ $(ConvertTo-HtmlSafe $d.warnings)</div>" } else { '' }
        $sellLbl = if ($d.kind -eq 'pc') { 'деталі' } else { 'продати' }
        $item = if ($d.kind -eq 'pc') { 'Розбір ПК' } else { $d.item }
@"
<a class="c $t" href="$(ConvertTo-HtmlSafe $d.url)">$img<div class="b">
<div><span class="rb $t">$label</span>$new</div>
<div class="i">$(ConvertTo-HtmlSafe $item)</div>
<div class="t">$(ConvertTo-HtmlSafe $d.title)</div>
<div class="bs">купити <b>$(Format-Uah $d.price)</b> → $sellLbl ≈ $(Format-Uah $d.sale)</div>
<div class="e$(if (-not $d.isFlip) { ' low' })">+$(Format-Uah $d.profit) грн</div>
<div class="m">📍 $(ConvertTo-HtmlSafe $d.city) · 🕒 $(Format-Posted $d.created)</div>$warn
</div></a>
"@
    }
    if ($buy.Count) {
        [void]$sb.Append("<h2>🔥 Купувати ($($buy.Count))</h2>")
        foreach ($d in $buy) { [void]$sb.Append((& $cardHtml $d)) }
    }
    if ($pcs.Count) {
        [void]$sb.Append("<h2>🧩 Розбір ПК ($($pcs.Count))</h2>")
        foreach ($d in $pcs) { [void]$sb.Append((& $cardHtml $d)) }
    }
    if ($rest.Count) {
        [void]$sb.Append("<details class='rest'><summary>▸ Інші прибуткові, але з малим заробітком ($($rest.Count))</summary>")
        foreach ($d in $rest) { [void]$sb.Append((& $cardHtml $d)) }
        [void]$sb.Append('</details>')
    }
    [void]$sb.Append('</div></body></html>')
    [IO.File]::WriteAllText($MobileFile, $sb.ToString(), (New-Object Text.UTF8Encoding $true))
}

# ---------------------------------------------------------------- Telegram

function Get-TgBase($s) {
    $base = if ($s.telegramApiBase) { $s.telegramApiBase } else { 'https://api.telegram.org' }
    "$base/bot$($s.telegramBotToken)"
}

function Invoke-Tg($s, [string]$method, $body) {
    $json = $body | ConvertTo-Json -Depth 6 -Compress
    for ($try = 1; $try -le 3; $try++) {
        try {
            return Invoke-RestMethod -Method Post -Uri "$(Get-TgBase $s)/$method" -ContentType 'application/json; charset=utf-8' `
                -Body ([Text.Encoding]::UTF8.GetBytes($json)) -TimeoutSec 30
        } catch {
            $msg = $_.Exception.Message
            # Ліміт Telegram (429) — чекаємо і повторюємо
            if ($msg -match '429') { Start-Sleep -Seconds (5 * $try); continue }
            if ($method -eq 'sendPhoto' -and $try -eq 1) { return $null }  # фото не завантажилось — надішлемо текстом
            Write-Warning "Telegram ($method): $msg"
            return $null
        }
    }
}

function Send-TgFile($s, [string]$path, [string]$caption) {
    try {
        Add-Type -AssemblyName System.Net.Http
        $client = New-Object System.Net.Http.HttpClient
        $client.Timeout = [TimeSpan]::FromSeconds(60)
        $form = New-Object System.Net.Http.MultipartFormDataContent
        $form.Add((New-Object System.Net.Http.StringContent([string]$s.telegramChatId)), 'chat_id')
        $form.Add((New-Object System.Net.Http.StringContent($caption, [Text.Encoding]::UTF8)), 'caption')
        $bytes = New-Object System.Net.Http.ByteArrayContent(, [IO.File]::ReadAllBytes($path))
        $bytes.Headers.ContentType = [System.Net.Http.Headers.MediaTypeHeaderValue]::Parse('text/html')
        $form.Add($bytes, 'document', [IO.Path]::GetFileName($path))
        $resp = $client.PostAsync("$(Get-TgBase $s)/sendDocument", $form).Result
        if (-not $resp.IsSuccessStatusCode) { Write-Warning "Telegram (sendDocument): $([int]$resp.StatusCode) $($resp.Content.ReadAsStringAsync().Result)" }
        $client.Dispose()
    } catch { Write-Warning "Telegram (sendDocument): $($_.Exception.Message)" }
}

# Коротко: чому угода вигідна. Лише факти, які впливають на рішення.
function Get-Why($d) {
    $w = @()
    if ($d.kind -eq 'pc') { $w += "деталі окремо дорожчі за ПК" }
    elseif ($d.discount -gt 0) { $w += "на $($d.discount)% дешевше ринку" }
    if ($d.droppedFrom) { $w += "продавець знизив з $(Format-Uah $d.droppedFrom)" }
    if ($d.newPrice) { $w += "новий від $(Format-Uah $d.newPrice)" }
    if ($d.daysToSell) { $w += "продається ~$($d.daysToSell) дн." }
    if ($null -ne $d.sellerDays -and $d.sellerDays -ge 365) { $w += "продавець $([math]::Floor($d.sellerDays / 365)) р. на OLX" }
    if ($d.delivery) { $w += 'OLX доставка' }
    if ($d.negotiable) { $w += 'торг' }
    $w -join ' · '
}

function Get-TgCaption($d) {
    $e = { param($t) ConvertTo-HtmlSafe $t }
    $head = if ($d.kind -eq 'pc') { '🧩 Розбір ПК: ' } elseif ($d.droppedFrom -and -not $d.isNew) { '📉 ' } else { '🔥 ' }
    $lines = @("<b>$head$(& $e $d.item) — $(Format-Uah $d.price) грн</b>", (& $e $d.title))
    if ($d.kind -eq 'pc') {
        $lines += "🧩 " + (& $e (($d.parts | ForEach-Object { "$($_.name) ≈ $(Format-Uah $_.value)" }) -join ' + ')) + " + решта ≈ $(Format-Uah $d.rest)"
    }
    $lines += "💰 <b>+$(Format-Uah $d.profit) грн</b> ($($d.roi)%) · продати за ≈ $(Format-Uah $d.sale) · ≈ $(Format-Uah $d.perDay) грн/день"
    $lines += "✅ " + (& $e (Get-Why $d))
    $lines += "💬 Пропонуйте $(Format-Uah $d.offer) грн"
    $lines += "📍 $(& $e $d.city) · 🕒 $(Format-Posted $d.created)"
    $text = $lines -join "`n"
    if ($text.Length -gt 1000) { $text = $text.Substring(0, 1000) }
    $text
}

function Test-InHours($hour, $range) {
    if (-not $range -or @($range).Count -lt 2) { return $false }
    $a = [int]$range[0]; $b = [int]$range[1]
    if ($a -le $b) { return $hour -ge $a -and $hour -lt $b }
    return $hour -ge $a -or $hour -lt $b      # через північ, напр. 23..8
}

# Розумні сповіщення:
#  - "гарячі" угоди (великий прибуток або швидкий оборот) — одразу, окремою карткою з фото і поясненням;
#  - решта вигідних — у черзі, приходять одним повідомленням-дайджестом у години digestHours;
#  - у тихі години нічого не надсилаємо, все чекає ранкового дайджесту;
#  - звичайні (не вигідні) нові оголошення в Telegram не йдуть — вони є на сайті.
function Send-Notifications($s, $candidates, $lookup, $feedCount) {
    $n = $s.notify
    $hotProfit = if ($n.hotMinProfit) { $n.hotMinProfit } else { 1500 }
    $hotPerDay = if ($n.hotMinPerDay) { $n.hotMinPerDay } else { 300 }
    $maxHot    = if ($n.maxHotPerScan) { [int]$n.maxHotPerScan } else { 3 }
    $now = Get-Date
    $nowIso = ConvertTo-Iso $now
    $quiet = Test-InHours $now.Hour $n.quietHours

    $st = @{ queue = @{}; lastDigest = '' }
    if (Test-Path $NotifyFile) {
        try {
            $j = Get-Content $NotifyFile -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($j.queue) { $j.queue.PSObject.Properties | ForEach-Object { $st.queue[$_.Name] = [string]$_.Value } }
            $st.lastDigest = [string]$j.lastDigest
        } catch {}
    }
    $tgOn = [bool]($s.telegramBotToken -and $s.telegramChatId)

    # "Гаряча" = і великий заробіток, і швидкий продаж (так само, як мітка 🔥 ТОП на сайті).
    $hot = @($candidates | Where-Object { $_.profit -ge $hotProfit -and $_.perDay -ge $hotPerDay } | Sort-Object perDay -Descending)
    $sentHot = @()
    if (-not $quiet) { $sentHot = @($hot | Select-Object -First $maxHot) }
    $sentIds = @{}; foreach ($d in $sentHot) { $sentIds[$d.id] = 1 }
    foreach ($d in $candidates) { if (-not $sentIds.ContainsKey($d.id) -and -not $st.queue.ContainsKey($d.id)) { $st.queue[$d.id] = $nowIso } }

    if ($tgOn) {
        foreach ($d in $sentHot) {
            $kb = @{ inline_keyboard = @(, @(@{ text = 'Відкрити на OLX'; url = $d.url })) }
            $caption = Get-TgCaption $d
            $ok = $null
            if ($d.photo) { $ok = Invoke-Tg $s 'sendPhoto' @{ chat_id = $s.telegramChatId; photo = $d.photo; caption = $caption; parse_mode = 'HTML'; reply_markup = $kb } }
            if (-not $ok) { Invoke-Tg $s 'sendMessage' @{ chat_id = $s.telegramChatId; text = $caption; parse_mode = 'HTML'; reply_markup = $kb; disable_web_page_preview = $true } | Out-Null }
            Start-Sleep -Milliseconds 1100
        }
    }

    # --- дайджест: чи настав черговий слот (напр. 9, 14, 19) з моменту останнього дайджесту
    $slot = $null
    foreach ($h in @($n.digestHours | Sort-Object)) {
        $t = $now.Date.AddHours([int]$h)
        if ($t -le $now) { $slot = $t }
    }
    if (-not $slot -and @($n.digestHours).Count) { $slot = $now.Date.AddDays(-1).AddHours([int](@($n.digestHours | Sort-Object)[-1])) }
    $digestDue = $slot -and ($st.lastDigest -lt (ConvertTo-Iso $slot)) -and -not $quiet
    $digestCount = 0
    if ($digestDue) {
        # Лише те, що досі є в продажу і досі вигідне.
        $items = @($st.queue.Keys | Where-Object { $lookup.ContainsKey($_) -and $lookup[$_].isFlip } | ForEach-Object { $lookup[$_] } | Sort-Object perDay -Descending)
        $digestCount = $items.Count
        if ($tgOn -and $items.Count) {
            $max = if ($n.digestMax) { [int]$n.digestMax } else { 10 }
            $lines = @("📋 <b>Дайджест OLX · $($now.ToString('HH:mm'))</b>", "Вигідних і досі в продажу: <b>$($items.Count)</b>. Найкращі:", '')
            $k = 0
            foreach ($d in ($items | Select-Object -First $max)) {
                $k++
                $tag = if ($d.kind -eq 'pc') { '🧩 ' } elseif ($d.droppedFrom) { '📉 ' } else { '' }
                $lines += "$k. $tag<a href=`"$($d.url)`">$(ConvertTo-HtmlSafe $d.item)</a> — $(Format-Uah $d.price) → <b>+$(Format-Uah $d.profit)</b> (≈$(Format-Uah $d.perDay)/день) · $(ConvertTo-HtmlSafe $d.city)"
            }
            if ($items.Count -gt $max) { $lines += "…і ще $($items.Count - $max) — на сторінці нижче." }
            Invoke-Tg $s 'sendMessage' @{ chat_id = $s.telegramChatId; parse_mode = 'HTML'; text = ($lines -join "`n"); disable_web_page_preview = $true } | Out-Null
            if ($n.sendPageWithDigest -ne $false) {
                Send-TgFile $s $MobileFile "Сторінка для телефона: усі нові оголошення за $($s.feedHours) год ($feedCount), вигідні зверху."
            }
        }
        $st.queue = @{}
        $st.lastDigest = $nowIso
    }

    # прибираємо з черги старше доби
    $old = ConvertTo-Iso ($now.AddHours(-24))
    foreach ($k in @($st.queue.Keys)) { if ($st.queue[$k] -lt $old) { $st.queue.Remove($k) } }
    [IO.File]::WriteAllText($NotifyFile, (@{ queue = $st.queue; lastDigest = $st.lastDigest } | ConvertTo-Json -Compress), (New-Object Text.UTF8Encoding $false))

    [pscustomobject]@{ Hot = $sentHot; Queued = $st.queue.Count; Digest = $digestCount; Quiet = $quiet }
}

function Show-WindowsNotification([string]$title, [string]$text) {
    try {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        $n = New-Object System.Windows.Forms.NotifyIcon
        $n.Icon = [System.Drawing.SystemIcons]::Information
        $n.BalloonTipTitle = $title
        $n.BalloonTipText = $text
        $n.Visible = $true
        $n.ShowBalloonTip(10000)
        Start-Sleep -Seconds 6
        $n.Dispose()
    } catch {}
}

function Invoke-Scan([bool]$openReport) {
    $cfg = Read-Config
    $s = $cfg.settings
    # У хмарі токен береться з секретів (змінних середовища), а не з файлу.
    if ($env:TELEGRAM_BOT_TOKEN) { $s.telegramBotToken = $env:TELEGRAM_BOT_TOKEN }
    if ($env:TELEGRAM_CHAT_ID) { $s.telegramChatId = $env:TELEGRAM_CHAT_ID }
    if (-not $TemplateFile -or -not (Test-Path $TemplateFile)) { throw "Не знайдено $TemplateFile" }

    $seen = @{}
    if (Test-Path $SeenFile) {
        (Get-Content $SeenFile -Raw -Encoding UTF8 | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $seen[$_.Name] = $_.Value }
    }
    $history = Read-History

    $items = @($cfg.items | Where-Object {
        ($_.enabled -ne $false) -and    # модель вимкнено в налаштуваннях на сайті
        (-not $Only -or $_.name -like "*$Only*") -and
        (-not $s.maxBuyPrice -or -not $_.minPrice -or $_.minPrice -le $s.maxBuyPrice)
    })
    # Готові ПК для розбору на запчастини — окремі запити в категорії комп'ютерів.
    $pcItems = @()
    if ($s.partOut -and $s.partOut.enabled -ne $false -and -not $Only) {
        $k = 0
        foreach ($q in $s.partOut.queries) { $k++; $pcItems += [pscustomobject]@{ name = "__pc$k"; query = $q; categoryId = $s.partOut.categoryId } }
    }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $rawAll = Get-AllOffers (@($items) + @($pcItems)) $s
    $fetchSec = [math]::Round($sw.Elapsed.TotalSeconds)
    $newPrices = Update-NewPrices $items $s
    $results = @()
    $taken = @{}   # одне оголошення може підійти під дві позиції — показуємо його лише раз
    $i = 0
    foreach ($item in $items) {
        $i++
        $np = if ($newPrices.ContainsKey($item.name)) { [double]$newPrices[$item.name][1] } else { 0 }
        $r = Find-Deals $item $rawAll[$item.name] $s $seen $history $np
        $r.deals = @($r.deals | Where-Object { -not $taken.ContainsKey($_.id) })
        foreach ($d in $r.deals) { $taken[$d.id] = 1 }
        $results += $r
        $fc = @($r.deals | Where-Object isFlip).Count
        $tr = if ($null -ne $r.trend) { '{0:+0;-0;0}%' -f $r.trend } else { '' }
        Write-Host ("[{0,2}/{1}] {2,-24} ринок {3,7:N0} {4,-5} вибірка {5,4}  кандидатів: {6}" -f $i, $items.Count, $r.name, $r.median, $tr, $r.listings, $fc) `
            -ForegroundColor $(if ($fc) { 'Green' } else { 'Gray' })
    }
    Save-History $history $s

    $pcRaw = @(); foreach ($p in $pcItems) { $pcRaw += @($rawAll[$p.name]) }
    $pcs = @(Find-PartOut $pcRaw $cfg.items $results $s $seen)

    $flips = @($results | ForEach-Object { $_.deals } | Where-Object isFlip | Sort-Object perDay -Descending)
    Write-Host "`n=== Кандидатів на перепродаж: $($flips.Count) (топ за прибутком на день обороту) ===" -ForegroundColor Cyan
    foreach ($d in ($flips | Select-Object -First 15)) {
        $tag = if ($d.isNew) { 'NEW ' } else { '    ' }
        Write-Host ("{0}+{1,6:N0} грн ({2,3}%, ~{3} грн/день)  купити {4,7:N0} -> продати {5,7:N0}  [{6}] {7} ({8})" -f `
            $tag, $d.profit, $d.roi, $d.perDay, $d.price, $d.sale, $d.item, $d.title, $d.city) -ForegroundColor $(if ($d.isNew) { 'Green' } else { 'White' })
    }
    $pcFlips = @($pcs | Where-Object isFlip)
    if ($pcItems.Count) {
        Write-Host "`n=== Розбір ПК: перевірено $($pcRaw.Count) оголошень, вигідних: $($pcFlips.Count) ===" -ForegroundColor Cyan
        foreach ($d in ($pcFlips | Select-Object -First 8)) {
            Write-Host ("  +{0,6:N0} грн  купити {1,7:N0}  [{2}] {3} ({4})" -f $d.profit, $d.price, (($d.parts | ForEach-Object { $_.name }) -join ' + '), $d.title, $d.city)
        }
    }

    # Нові оголошення: стрічка за feedHours годин (для сайту і сторінки на телефоні).
    $allDeals = @($results | ForEach-Object { $_.deals })
    $feedSince = ConvertTo-Iso ((Get-Date).AddHours(-$s.feedHours))
    $feed = @($allDeals | Where-Object { $_.created -ge $feedSince } | Sort-Object created -Descending)

    # Що варте сповіщення: лише ВИГІДНІ — нові (не старші за telegramMaxAgeHours),
    # стали вигідними після знижки ціни, і нові ПК на розбір.
    $tgAge = if ($s.telegramMaxAgeHours) { $s.telegramMaxAgeHours } else { 3 }
    $tgSince = ConvertTo-Iso ((Get-Date).AddHours(-$tgAge))
    $newDealFlips = @($flips | Where-Object { $_.isNew -and $_.created -ge $tgSince })
    $dropFlips = @($allDeals | Where-Object { $_.droppedFrom -and $_.isFlip -and -not $_.isNew })
    $pcFresh = @($pcFlips | Where-Object { $_.isNew -and $_.created -ge $tgSince })
    $candidates = @(@($newDealFlips) + @($pcFresh) + @($dropFlips))

    $newIds = @{}; foreach ($d in $allDeals) { if ($d.isNew) { $newIds[$d.id] = 1 } }
    foreach ($d in $pcs) { if ($d.isNew) { $newIds[$d.id] = 1 } }
    Write-MobilePage $feed $newIds $s $pcFlips $flips

    $lookup = @{}; foreach ($d in (@($allDeals) + @($pcs))) { $lookup[$d.id] = $d }
    $note = Send-Notifications $s $candidates $lookup $feed.Count
    Write-Host ("Завантаження: {0} с, увесь скан: {1} с. Нових вигідних: {2} (гарячих надіслано: {3}, у черзі на дайджест: {4}{5}{6})" -f `
        $fetchSec, [math]::Round($sw.Elapsed.TotalSeconds), $candidates.Count, @($note.Hot).Count, $note.Queued,
        $(if ($note.Digest) { ", дайджест: $($note.Digest)" } else { '' }), $(if ($note.Quiet) { ', тихі години' } else { '' })) -ForegroundColor Cyan

    foreach ($d in (@($results | ForEach-Object { $_.deals }) + @($pcs))) { if (-not $seen.ContainsKey($d.id)) { $seen[$d.id] = ConvertTo-Iso (Get-Date) } }
    $cut = ConvertTo-Iso ((Get-Date).AddDays(-60))
    foreach ($k in @($seen.Keys)) { if ([string]$seen[$k] -lt $cut) { $seen.Remove($k) } }
    $seen | ConvertTo-Json | Set-Content $SeenFile -Encoding UTF8

    Write-Report $results $s $pcs
    Write-Host "`nСайт: $ReportFile" -ForegroundColor Cyan
    if ($openReport -and -not $IsCloud) { Start-Process $ReportFile }

    # Сповіщення Windows — лише про гарячі угоди (як і миттєві в Telegram).
    $hotList = @($note.Hot)
    if ($hotList.Count -gt 0 -and $s.windowsNotifications -and -not $IsCloud) {
        $best = $hotList[0]
        Show-WindowsNotification "OLX Flip: гарячих угод $($hotList.Count)" ("{0} за {1:N0} грн, прибуток ~{2:N0} грн" -f $best.item, $best.price, $best.profit)
    }
}

if ($Watch) {
    $first = $true
    while ($true) {
        try { Invoke-Scan ($first -and -not $NoOpen) } catch { Write-Warning "Помилка скану: $($_.Exception.Message)" }
        $first = $false
        Write-Host "Наступна перевірка через $Interval хв (Ctrl+C - зупинити). Оновіть сторінку в браузері після скану.`n" -ForegroundColor DarkGray
        Start-Sleep -Seconds ($Interval * 60)
    }
} else {
    Invoke-Scan (-not $NoOpen)
}
