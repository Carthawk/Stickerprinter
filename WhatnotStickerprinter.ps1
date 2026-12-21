# ==========================================================
#  Whatnot Stickerprinter
#  Print bij elke verkoop in je Whatnot-show automatisch
#  een sticker (koper + bestelnummer) op je DYMO.
# ==========================================================

Add-Type -AssemblyName System.Windows.Forms
try {
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic
[System.Windows.Forms.Application]::EnableVisualStyles()
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$AppVersion = '3.30'
$ApiBase    = 'https://api.whatnot.com/seller-api/rest/v2'
# ---------- Zwart-goud thema ----------
$ThBg     = [System.Drawing.Color]::FromArgb(12, 10, 14)
$ThPanel  = [System.Drawing.Color]::FromArgb(20, 16, 18)
$ThField  = [System.Drawing.Color]::FromArgb(28, 22, 18)
$ThDark   = [System.Drawing.Color]::FromArgb(35, 26, 19)
$ThText   = [System.Drawing.Color]::FromArgb(240, 230, 210)
$ThDim    = [System.Drawing.Color]::FromArgb(154, 144, 131)
$ThGold   = [System.Drawing.Color]::FromArgb(232, 190, 92)
$ThGold2  = [System.Drawing.Color]::FromArgb(196, 146, 48)
$ThGreen  = [System.Drawing.Color]::FromArgb(46, 160, 67)
$ThGreenText = [System.Drawing.Color]::FromArgb(95, 208, 104)
$ThRed    = [System.Drawing.Color]::FromArgb(255, 105, 95)
$ThLine   = [System.Drawing.Color]::FromArgb(58, 44, 26)
$DataDir    = Join-Path $env:APPDATA 'WhatnotStickerprinter'
if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir | Out-Null }
$ConfigPath = Join-Path $DataDir 'config.json'
$SeenPath   = Join-Path $DataDir 'geprint.json'
$LogPath    = Join-Path $DataDir 'log.txt'
$BuyersPath = Join-Path $DataDir 'kopers.json'
$Euro       = [string][char]0x20AC

function Write-Log($msg) {
    try { Add-Content -Path $LogPath -Value ("{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg) -Encoding UTF8 } catch {}
}

# ---------- Hulpfunctie: JSON-lijst veilig inlezen ----------
function Read-JsonList($path) {
    $out = New-Object System.Collections.ArrayList
    if (-not (Test-Path $path)) { return ,$out }
    $raw = Get-Content $path -Raw -Encoding UTF8
    if (-not $raw -or -not $raw.Trim()) { return ,$out }
    $parsed = $raw | ConvertFrom-Json
    $stack = New-Object System.Collections.Stack
    $stack.Push($parsed)
    while ($stack.Count -gt 0) {
        $x = $stack.Pop()
        if ($null -eq $x) { continue }
        if ($x -is [System.Array]) { foreach ($y in $x) { $stack.Push($y) } }
        else { [void]$out.Add($x) }
    }
    return ,$out
}

# ---------- Instellingen ----------
function Load-Config {
    $c = [ordered]@{ TokenEnc = ''; Printer = ''; IntervalSec = 5; OnlyShows = $true; LogoPath = ''; InstallTime = ''; PaperName = ''; OffXmm = 0; OffYmm = 0; ScalePct = 100; PerBuyer = $true; BreakWords = 'break, spot'; BreakRound = 1; UpdateUrl = ''; RequirePaid = $true; FlashSets = ''; QueueHotkeys = $false; BigFlashPanel = $true; ObsPort = 4455; ObsPassEnc = ''; ObsHitSource = ''; ObsBanSource = ''; ObsBreakSource = ''; FollowCount = 0; FollowGoal = 0; FollowPlatform = 'Whatnot'; SingleMode = $false; SkipBreaks = $true; GiveawayHidden = $false; RemotePinEnc = ''; RemoteLastTs = 0; BannerUpdated = ''; PrevBanner = ''; PrintMode = 'queue'; QModeSet = $false; BannerAfterUpdate = $false; GiveawayWords = 'giveaway,give away,gift card,giftcard,cadeaukaart,cadeaubon'; GiveawayPrize = 'Whatnot giftcard' }
    if (Test-Path $ConfigPath) {
        try {
            $j = Get-Content $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($k in @('TokenEnc','Printer','IntervalSec','OnlyShows','LogoPath','InstallTime','PaperName','OffXmm','OffYmm','ScalePct','PerBuyer','BreakWords','BreakRound','UpdateUrl','RequirePaid','FlashSets','QueueHotkeys','BigFlashPanel','ObsPort','ObsPassEnc','ObsHitSource','ObsBanSource','ObsBreakSource','FollowCount','FollowGoal','FollowPlatform','SingleMode','SkipBreaks','GiveawayHidden','RemotePinEnc','RemoteLastTs','BannerUpdated','PrevBanner','PrintMode','QModeSet','BannerAfterUpdate','GiveawayWords','GiveawayPrize')) {
                if ($null -ne $j.$k) { $c[$k] = $j.$k }
            }
        } catch { Write-Log "Instellingen onleesbaar: $_" }
    }
    # Eenmalig (v3.15): labels voortaan pas bij 'Volgende'
    if (-not $c.QModeSet) { $c.PrintMode = 'queue'; $c.QModeSet = $true }
    return $c
}
function Save-Config {
    try { ($script:Config | ConvertTo-Json) | Set-Content -Path $ConfigPath -Encoding UTF8 } catch { Write-Log "Opslaan mislukt: $_" }
}
function Get-Token {
    if (-not $script:Config.TokenEnc) { return $null }
    try {
        $ss = $script:Config.TokenEnc | ConvertTo-SecureString
        $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss)
        try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) }
        finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
    } catch { return $null }
}
function Set-Token($plain) {
    # Versleuteld opgeslagen met je Windows-account (alleen leesbaar op deze pc, door jou)
    $ss = ConvertTo-SecureString $plain -AsPlainText -Force
    $script:Config.TokenEnc = ConvertFrom-SecureString $ss
    Save-Config
}

# ---------- Al geprinte orders onthouden ----------
$script:Seen = New-Object 'System.Collections.Generic.HashSet[string]'
$script:Pending = @{}   # order-id -> moment eerst gezien (nog niet betaald)
$script:FirstRun = -not (Test-Path $SeenPath)
if (-not $script:FirstRun) {
    try {
        foreach ($id in (Read-JsonList $SeenPath)) {
            # Oude, verkeerd opgeslagen regels bevatten meerdere ID's met spaties ertussen
            foreach ($part in ([string]$id -split '\s+')) { if ($part) { [void]$script:Seen.Add($part) } }
        }
    } catch { Write-Log "Geprint-bestand onleesbaar: $_" }
}
function Save-Seen {
    try { ConvertTo-Json -InputObject @($script:Seen) -Compress | Set-Content $SeenPath -Encoding UTF8 } catch {}
}

# ---------- Kopers per show (voor extra stickers) ----------
$script:Buyers = @{}
$script:CurrentShow = ''
if (Test-Path $BuyersPath) {
    try {
        $latest = ''
        foreach ($b in (Read-JsonList $BuyersPath)) {
            if (-not $b.Key -or $b.Key -is [System.Array] -or $b.Aankopen -is [System.Array]) { continue }
            $script:Buyers[[string]$b.Key] = $b
            if ([string]$b.LastTime -gt $latest) { $latest = [string]$b.LastTime; $script:CurrentShow = [string]$b.ShowId }
        }
    } catch { Write-Log "Kopers-bestand onleesbaar: $_" }
}
function Save-Buyers {
    try {
        $cut = (Get-Date).AddDays(-14).ToString('o')
        $keep = @($script:Buyers.Values | Where-Object { [string]$_.LastTime -ge $cut })
        ConvertTo-Json -InputObject $keep -Depth 3 | Set-Content $BuyersPath -Encoding UTF8
    } catch { Write-Log "Kopers opslaan mislukt: $_" }
}
function Update-Buyer($o, $data, [bool]$printed) {
    Add-ToQueue $o $data
    Update-BuyerOnly $o $data $printed
}
function Update-BuyerOnly($o, $data, [bool]$printed) {
    if (-not ($o.show_id -and $o.buyer -and $o.buyer.username)) { return }
    $key = ("B|{0}|{1}" -f $o.show_id, $o.buyer.username).ToLower()
    $b = $script:Buyers[$key]
    if (-not $b) {
        $b = [pscustomobject]@{ Key = $key; ShowId = [string]$o.show_id; Buyer = $data.Buyer; Aankopen = 0; Stickers = 0; EersteOrder = $data.OrderId; LastTime = '' }
        $script:Buyers[$key] = $b
    }
    $b.Aankopen = [int]$b.Aankopen + 1
    if ($printed) { $b.Stickers = [int]$b.Stickers + 1 }
    $b.LastTime = (Get-Date).ToString('o')
    $script:CurrentShow = $b.ShowId
}

# ---------- Whatnot API ----------
function Invoke-Whatnot($path) {
    $token = Get-Token
    if (-not $token) { throw 'GEEN_SLEUTEL' }
    $resp = Invoke-WebRequest -Uri ($ApiBase + $path) -Headers @{ Authorization = "Bearer $token" } -UseBasicParsing -TimeoutSec 15
    $text = [Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray())
    return ($text | ConvertFrom-Json)
}
function Get-HttpCode($err) {
    try { return [int]$err.Exception.Response.StatusCode } catch { return 0 }
}
function Get-UtcTime($v) {
    if ($null -eq $v -or "$v" -eq '') { return $null }
    if ($v -is [datetime]) { return $v.ToUniversalTime() }
    try { return [DateTime]::Parse([string]$v, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal -bor [Globalization.DateTimeStyles]::AssumeUniversal) }
    catch { return $null }
}
function Get-InstallTime { return (Get-UtcTime $script:Config.InstallTime) }

function Format-Money($m) {
    if (-not $m) { return '' }
    $amt = 0.0
    [void][double]::TryParse([string]$m.amount, [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$amt)
    $sym = switch ([string]$m.currency) { 'EUR' { $Euro } 'USD' { '$' } 'GBP' { [string][char]0x00A3 } default { "$($m.currency)" } }
    return $sym + ' ' + $amt.ToString('N2', [Globalization.CultureInfo]'nl-NL')
}
# ---------- Giveaway-winnaar (special effect in de banner) ----------
$script:Winner = $null
function Test-IsGiveaway($order, $data) {
    try {
        $words = @(([string]$script:Config.GiveawayWords).Split(',') | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ })
        foreach ($t in @($data.Titles)) { $tl = ([string]$t).ToLower(); foreach ($w in $words) { if ($tl.Contains($w)) { return $true } } }
        $amt = $null
        if ($order.amounts -and $order.amounts.subtotal) { $a = 0.0; if ([double]::TryParse([string]$order.amounts.subtotal.amount, [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$a)) { $amt = $a } }
        if ($amt -ne $null -and $amt -eq 0) { return $true }
    } catch {}
    return $false
}
function Get-GiveawayPrize($data) {
    if (Test-IsGiftcard $data) { return [string]$script:Config.GiveawayPrize }
    $t0 = [string](@($data.Titles)[0])
    if ($t0) { $p = ($t0 -replace '(?i)give ?away', ' ').Trim(' ', '-', ':', '|', [char]0x2013); if ($p) { return $p } }
    return [string]$script:Config.GiveawayPrize
}
function Test-IsGiftcard($data) {
    foreach ($t in @($data.Titles)) { if (([string]$t) -match '(?i)gift ?card|cadeaukaart|cadeaubon') { return $true } }
    return $false
}
function Set-Winner([string]$buyer, [string]$prize) {
    if (-not $buyer) { return }
    if ($buyer -notmatch '^@') { $buyer = '@' + $buyer.Trim() }
    $script:Winner = [ordered]@{ buyer = $buyer; prize = $prize; time = (Get-Date).ToString('o') }
    Write-Log "Giveaway-winnaar in de banner: $buyer ($prize)"
    try { Refresh-Queue } catch {}
}
function Test-IsBreak($titles) {
    $words = @(([string]$script:Config.BreakWords).Split(',') | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ })
    if ($words.Count -eq 0) { return $false }
    $all = (@($titles) -join ' ').ToLower()
    foreach ($w in $words) { if ($all.Contains($w)) { return $true } }
    return $false
}

function Get-BreakId($items) {
    # Welke break is dit? Eerst via het product-ID, anders via de titel zonder spotnummer
    foreach ($it in @($items)) {
        $pi = $it.purchased_item
        foreach ($v in @($pi.product_id, $pi.product.id, $it.product_id)) {
            if ($v) { return 'P' + [string]$v }
        }
    }
    foreach ($it in @($items)) {
        $t = ([string]$it.purchased_item.title).ToLower()
        if (-not $t) { continue }
        $t = [regex]::Replace($t, '(spot|plek|slot)\s*#?\s*\d+', '')
        $t = ($t -split '\s[-\u2013|:]\s')[0]
        $t = [regex]::Replace($t, '\s+', ' ').Trim()
        if ($t) { return 'T' + $t }
    }
    return 'onbekend'
}
$script:BreakLogCount = 0

function New-LabelData($order) {
    $items = @()
    try { $items = @((Invoke-Whatnot "/orders/$($order.id)/items?limit=50&reverse=false").data) }
    catch { Write-Log "Producten ophalen mislukt voor order $($order.id): $_" }
    $titles = @()
    foreach ($it in $items) {
        $t = [string]$it.purchased_item.title
        if (-not $t) { continue }
        if ($it.quantity -gt 1) { $t = "$($it.quantity)x $t" }
        $titles += $t
    }
    if ($titles.Count -eq 0)     { $product = '(product onbekend)' }
    elseif ($titles.Count -eq 1) { $product = $titles[0] }
    else                         { $product = "$($titles[0])  (+$($titles.Count - 1) meer)" }

    if ($script:BreakLogCount -lt 3 -and $items.Count -gt 0 -and (Test-IsBreak $titles)) {
        $script:BreakLogCount++
        Write-Log ("Break-order {0} producten: {1}" -f $order.id, (ConvertTo-Json -InputObject @($items) -Depth 5 -Compress))
    }
    if ($order.buyer -and $order.buyer.username) { $buyer = '@' + $order.buyer.username }
    else { $buyer = '(koper onbekend)'; $script:BuyerMissing = $true }

    [pscustomobject]@{
        OrderId = [string]$order.id
        Buyer   = $buyer
        Product = $product
        Price   = (Format-Money $order.amounts.subtotal)
        Time    = (Get-Date)
        IsBreak = (Test-IsBreak $titles)
        BreakId = (Get-BreakId $items)
        Titles  = $titles
    }
}

# ---------- Printen ----------
$script:LogoImg = $null
function Load-Logo {
    if ($script:LogoImg) { $script:LogoImg.Dispose(); $script:LogoImg = $null }
    $lp = [string]$script:Config.LogoPath
    if (-not $lp -or -not (Test-Path $lp)) { return }
    try {
        # Kopie in het geheugen, zodat het bestand zelf niet op slot gaat
        $ms = New-Object System.IO.MemoryStream(,[System.IO.File]::ReadAllBytes($lp))
        $tmp = [System.Drawing.Image]::FromStream($ms)
        $script:LogoImg = New-Object System.Drawing.Bitmap($tmp)
        $tmp.Dispose(); $ms.Dispose()
    } catch { Write-Log "Logo laden mislukt: $_"; $script:LogoImg = $null }
}

function Get-FitFont($g, $text, $maxW, $startSize, $style) {
    $size = [double]$startSize
    while ($true) {
        $f = New-Object System.Drawing.Font('Segoe UI', [single]$size, $style)
        if ($g.MeasureString($text, $f).Width -le $maxW -or $size -le 7) { return $f }
        $f.Dispose(); $size -= 1
    }
}

function Draw-Label($ev, $d) {
    $g = $ev.Graphics
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $pb = $ev.PageBounds
    $hx = $ev.PageSettings.HardMarginX; $hy = $ev.PageSettings.HardMarginY
    try { $vc = $g.VisibleClipBounds } catch { $vc = $null }
    $script:LastDiag = ("Printer: {0} | Papier: {1} ({2:N0} x {3:N0} mm) | Liggend: {4} | Pagina: {5}x{6} | Harde marge: {7}/{8} | Zichtbaar: {9}" -f
        $ev.PageSettings.PrinterSettings.PrinterName, $ev.PageSettings.PaperSize.PaperName,
        ($ev.PageSettings.PaperSize.Width * 0.254), ($ev.PageSettings.PaperSize.Height * 0.254),
        $ev.PageSettings.Landscape, $pb.Width, $pb.Height, $hx, $hy, $vc)
    Write-Log $script:LastDiag

    # Kalibratie: verschuiven (mm) en schalen (%), plus correctie voor de harde printermarge
    $mm = 100 / 25.4
    $g.TranslateTransform([single](-$hx + [double]$script:Config.OffXmm * $mm), [single](-$hy + [double]$script:Config.OffYmm * $mm))
    $sc = [Math]::Max(0.3, [double]$script:Config.ScalePct / 100)
    $g.ScaleTransform([single]$sc, [single]$sc)

    # Tekenen op de echte labelmaat (liggend), los van wat de driver doorgeeft
    $LW = [int]$script:LabelW; $LH = [int]$script:LabelH
    if ($LW -lt 50 -or $LH -lt 30) { $LW = 213; $LH = 98 }
    $b = New-Object System.Drawing.Rectangle(0, 0, $LW, $LH)
    $k = [Math]::Max(0.8, [Math]::Min(1.6, $LH / 98.0))
    $padX = 10 * $k; $padY = 5 * $k
    $x = $b.X + $padX; $y = $b.Y + $padY
    $w = $b.Width - 2 * $padX
    $bottom = $b.Y + $b.Height - $padY
    $black = [System.Drawing.Brushes]::Black

    # Logo links, vierkant vak over de volle hoogte
    if ($script:LogoImg -and -not ($d.Custom -and $d.NoLogo)) {
        $box = $b.Height - 2 * $padY
        $img = $script:LogoImg
        $scale = [Math]::Min($box / $img.Width, $box / $img.Height)
        $lw = $img.Width * $scale; $lh = $img.Height * $scale
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.DrawImage($img, [single]$x, [single]($b.Y + $padY + ($box - $lh) / 2), [single]$lw, [single]$lh)
        $x += $lw + 6 * $k
        $w -= $lw + 6 * $k
    }

    # Eigen sticker (zelf getypt): grote regel + eventueel een kleinere tweede regel
    if ($d.Custom) {
        $l1 = [string]$d.Buyer; $l2 = [string]$d.Line2
        $areaH = $bottom - $y
        $bold = [System.Drawing.FontStyle]::Bold
        $m1 = $(if ($l2) { 22 * $k } else { 30 * $k }); $m2 = 14 * $k
        while ($true) {
            $f1 = Get-FitFont $g $l1 $w $m1 $bold
            $h1 = $g.MeasureString($l1, $f1).Height
            $f2 = $null; $h2 = 0
            if ($l2) { $f2 = Get-FitFont $g $l2 $w $m2 ([System.Drawing.FontStyle]::Regular); $h2 = $g.MeasureString($l2, $f2).Height }
            if (($h1 + $h2) -le ($areaH + 6 * $k) -or $m1 -le 8) { break }
            $f1.Dispose(); if ($f2) { $f2.Dispose() }
            $m1 -= 1; if ($m2 -gt 8) { $m2 -= 0.5 }
        }
        $top = $y + [Math]::Max(0, ($areaH - $h1 - $h2) / 2)
        $sf = New-Object System.Drawing.StringFormat; $sf.Alignment = [System.Drawing.StringAlignment]::Center
        $g.DrawString($l1, $f1, $black, (New-Object System.Drawing.RectangleF([single]$x, [single]$top, [single]$w, [single]($h1 + 2))), $sf)
        if ($l2) { $g.DrawString($l2, $f2, $black, (New-Object System.Drawing.RectangleF([single]$x, [single]($top + $h1 - 2 * $k), [single]$w, [single]($h2 + 2))), $sf); $f2.Dispose() }
        $f1.Dispose(); $sf.Dispose()
        $ev.HasMorePages = $false
        return
    }

    # Koper bovenaan: zo groot mogelijk, maar altijd op 1 regel
    $fUser = Get-FitFont $g $d.Buyer $w (16 * $k) ([System.Drawing.FontStyle]::Bold)
    $g.DrawString($d.Buyer, $fUser, $black, [single]$x, [single]$y)

    # Bestelnummer onderaan
    $nr = '#' + $d.OrderId
    $fNr = Get-FitFont $g $nr $w (14 * $k) ([System.Drawing.FontStyle]::Bold)
    $nrH = $g.MeasureString($nr, $fNr).Height
    $g.DrawString($nr, $fNr, $black, [single]$x, [single]($bottom - $nrH))
    $fSmall = New-Object System.Drawing.Font('Segoe UI', [single](7 * $k))
    $smallH = $g.MeasureString('Bestelnummer', $fSmall).Height
    $g.DrawString('Bestelnummer', $fSmall, $black, [single]($x + 2), [single]($bottom - $nrH - $smallH + 4))

    $fUser.Dispose(); $fNr.Dispose(); $fSmall.Dispose()
    $ev.HasMorePages = $false
}

function Find-PaperSize($pset) {
    $sizes = @($pset.PaperSizes)
    $pn = [string]$script:Config.PaperName
    if ($pn -match '^CUSTOM:(\d+)x(\d+)$') {
        # Eigen labelmaat (honderdste inch, lang x kort): eerst kijken of de driver die maat kent
        $L = [int]$Matches[1]; $S = [int]$Matches[2]
        foreach ($p in $sizes) {
            $a = [Math]::Min($p.Width, $p.Height); $c = [Math]::Max($p.Width, $p.Height)
            if ([Math]::Abs($a - $S) -le 6 -and [Math]::Abs($c - $L) -le 8) { return $p }
        }
        return (New-Object System.Drawing.Printing.PaperSize('Eigen maat', $S, $L))
    }
    if ($pn) {
        foreach ($p in $sizes) { if ($p.PaperName -eq $pn) { return $p } }
    }
    foreach ($p in $sizes) { if ($p.PaperName -match '11352') { return $p } }
    # Op maat zoeken: 25 x 54 mm (98 x 213 honderdste inch), beide kanten op
    foreach ($p in $sizes) {
        $a = [Math]::Min($p.Width, $p.Height); $c = [Math]::Max($p.Width, $p.Height)
        if ([Math]::Abs($a - 98) -le 8 -and [Math]::Abs($c - 213) -le 12) { return $p }
    }
    return $null
}

function Print-Label($data) {
    $doc = New-Object System.Drawing.Printing.PrintDocument
    try {
        $doc.DocumentName = "Whatnot sticker $($data.OrderId)"
        if ($script:Config.Printer) { $doc.PrinterSettings.PrinterName = $script:Config.Printer }
        if (-not $doc.PrinterSettings.IsValid) { throw "Printer '$($script:Config.Printer)' niet gevonden" }
        $ps = Find-PaperSize $doc.PrinterSettings
        if (-not $ps) { $ps = New-Object System.Drawing.Printing.PaperSize('11352', 98, 213); Write-Log 'Geen 11352-papierformaat gevonden bij deze printer, eigen formaat gebruikt' }
        $doc.DefaultPageSettings.PaperSize = $ps
        $script:LabelW = [Math]::Max($ps.Width, $ps.Height); $script:LabelH = [Math]::Min($ps.Width, $ps.Height)
        $doc.DefaultPageSettings.Landscape = ($ps.Width -lt $ps.Height)
        $doc.DefaultPageSettings.Margins = New-Object System.Drawing.Printing.Margins(0, 0, 0, 0)
        $doc.OriginAtMargins = $false
        $doc.PrintController = New-Object System.Drawing.Printing.StandardPrintController
        $doc.PrinterSettings.Copies = 1
        $script:CurrentLabel = $data
        $doc.add_PrintPage({ param($s, $ev) Draw-Label $ev $script:CurrentLabel })
        $doc.Print()
    } finally { $doc.Dispose() }
}

# ---------- Automatisch updaten via GitHub ----------
$script:RestartAfterClose = $false
function Get-RawBase($url) {
    # Accepteert https://github.com/naam/repo of https://raw.githubusercontent.com/naam/repo/main
    $u = ([string]$url).Trim().TrimEnd('/')
    if (-not $u) { return '' }
    if ($u -match '^https://github\.com/([^/]+)/([^/]+?)(\.git)?(/.*)?$') { return "https://raw.githubusercontent.com/$($Matches[1])/$($Matches[2])/main" }
    return $u
}
function Get-WebBytes($url) {
    # GitHub: eerst via de GitHub-API (altijd meteen de nieuwste), raw.githubusercontent.com bewaart oude versies tot ~5 minuten
    if ($url -match '^https://raw\.githubusercontent\.com/([^/]+)/([^/]+)/([^/]+)/(.+)$') {
        try {
            $api = "https://api.github.com/repos/$($Matches[1])/$($Matches[2])/contents/$($Matches[4])?ref=$($Matches[3])"
            $ra = Invoke-WebRequest -Uri $api -UseBasicParsing -TimeoutSec 30 -Headers @{ Accept = 'application/vnd.github.raw'; 'User-Agent' = 'TCGPlug-Tool'; 'Cache-Control' = 'no-cache' }
            return $ra.RawContentStream.ToArray()
        } catch { Write-Log "GitHub-API niet gelukt, probeer raw-adres: $_" }
    }
    $sep = '?'; if ($url.Contains('?')) { $sep = '&' }
    $r = Invoke-WebRequest -Uri ($url + $sep + 't=' + [DateTime]::UtcNow.Ticks) -UseBasicParsing -TimeoutSec 10 -Headers @{ 'Cache-Control' = 'no-cache' }
    return $r.RawContentStream.ToArray()
}
function Check-Update([bool]$manual) {
    $base = Get-RawBase $script:Config.UpdateUrl
    if (-not $base) {
        if ($manual) { [System.Windows.Forms.MessageBox]::Show('Er is nog geen update-adres ingesteld (Instellingen).', 'Updates') | Out-Null }
        return
    }
    try {
        $remote = ([Text.Encoding]::UTF8.GetString((Get-WebBytes "$base/version.txt"))).Trim([char]0xFEFF, ' ', "`r", "`n", "`t")
        $rv = [version]$remote; $lv = [version]$AppVersion
    } catch {
        Write-Log "Update-check mislukt: $_"
        if ($manual) { [System.Windows.Forms.MessageBox]::Show("Kon niet controleren op updates:`n$($_.Exception.Message)", 'Updates') | Out-Null }
        return
    }
    if ($rv -le $lv) {
        if ($manual) { [System.Windows.Forms.MessageBox]::Show("Je hebt de nieuwste versie (v$AppVersion).", 'Updates') | Out-Null }
        return
    }
    if (-not $manual) {
        # Niet storen: alleen de knop 'Nieuwe versie' laten zien
        $script:UpdateAvailable = $remote
        Show-UpdateButton
        return
    }
    $ans = [System.Windows.Forms.MessageBox]::Show("Er is een nieuwe versie beschikbaar: v$remote (je hebt nu v$AppVersion).`n`nNu bijwerken? Het programma start daarna vanzelf opnieuw.", 'Update beschikbaar', 'YesNo', 'Question')
    if ($ans -ne 'Yes') { return }
    Do-Update $remote
}

function Do-Update([string]$remote, [bool]$quiet = $false) {
    if ($script:FlashActive) {
        [System.Windows.Forms.MessageBox]::Show('Er loopt nu een flashsale. Bijwerken kan zodra de flashsale klaar is.', 'Update') | Out-Null
        return
    }
    $base = Get-RawBase $script:Config.UpdateUrl
    try {
        $bytes = Get-WebBytes "$base/WhatnotStickerprinter.ps1"
        $text = [Text.Encoding]::UTF8.GetString($bytes)
        # Veiligheidscontroles: is dit echt de stickerprinter, met het juiste versienummer, zonder fouten?
        if (-not $text.Contains('Whatnot Stickerprinter')) { throw 'Het gedownloade bestand is niet de stickerprinter.' }
        if ($text -notmatch ("\`$AppVersion = '" + [regex]::Escape($remote) + "'")) { throw "Versienummer in het bestand klopt niet met version.txt ($remote)." }
        $errs = $null; [void][System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$errs)
        if ($errs -and $errs.Count -gt 0) { throw "Het nieuwe bestand bevat fouten: $($errs[0].Message)" }

        $me = Join-Path $PSScriptRoot 'WhatnotStickerprinter.ps1'
        Copy-Item $me (Join-Path $PSScriptRoot 'WhatnotStickerprinter.vorige-versie.ps1') -Force
        [System.IO.File]::WriteAllBytes($me, $bytes)
        foreach ($extra in @('LEES MIJ EERST - Uitleg.txt')) {
            try { [System.IO.File]::WriteAllBytes((Join-Path $PSScriptRoot $extra), (Get-WebBytes ("$base/" + [uri]::EscapeDataString($extra)))) } catch { Write-Log "Extra bestand $extra niet bijgewerkt: $_" }
        }
        Write-Log "Bijgewerkt van v$AppVersion naar v$remote"
        $script:Config.BannerAfterUpdate = $true; Save-Config
        $script:RestartAfterClose = $true
        $form.Close()
    } catch {
        Write-Log "Update mislukt: $_"
        if ($quiet) { try { Send-RemoteStatus ('Update mislukt: ' + $_.Exception.Message) } catch {}; return }
        [System.Windows.Forms.MessageBox]::Show("Bijwerken is niet gelukt, de huidige versie blijft gewoon werken.`n`n$($_.Exception.Message)", 'Update') | Out-Null
    }
}

function Show-UpdateButton {
    try {
        if ($script:UpdateAvailable -and $btnUpdate) {
            $btnUpdate.Text = [char]0x2B06 + "  Nieuwe versie v$($script:UpdateAvailable) - klik om bij te werken"
            $btnUpdate.Visible = $true; $btnUpdate.BringToFront()
        }
    } catch {}
}

# ---------- Maar één keer tegelijk draaien ----------
# Draait de tool al (bijv. twee keer geopend)? Dan zou elke bestelling twee stickers krijgen.
$script:InstanceMutex = New-Object System.Threading.Mutex($false, 'Local\TCGPlugStickerprinterTool')
$gotMutex = $false
try { $gotMutex = $script:InstanceMutex.WaitOne(15000) } catch [System.Threading.AbandonedMutexException] { $gotMutex = $true }
if (-not $gotMutex) {
    [System.Windows.Forms.MessageBox]::Show("De tool draait al.`n`nKijk onderin de taakbalk: daar staat hij al open. Hij hoeft maar één keer aan te staan.", 'Whatnot tool') | Out-Null
    exit
}

# ---------- Venster ----------
$script:Config = Load-Config
$script:UpdateAvailable = $null
if (-not $script:Config.UpdateUrl) { $script:Config.UpdateUrl = 'https://github.com/Carthawk/Stickerprinter' }
if (-not $script:Config.InstallTime -and -not $script:FirstRun) { $script:Config.InstallTime = [DateTime]::UtcNow.ToString('o'); Save-Config }
$script:Running = $false
$script:Busy = $false
$script:BuyerMissing = $false

$form = New-Object System.Windows.Forms.Form
$form.Text = "Whatnot Stickerprinter  v$AppVersion"
$form.Size = New-Object System.Drawing.Size(980, 620)
$form.StartPosition = 'CenterScreen'
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
$form.MinimumSize = New-Object System.Drawing.Size(640, 400)

$status = New-Object System.Windows.Forms.Label
$status.Location = New-Object System.Drawing.Point(12, 10)
$status.Size = New-Object System.Drawing.Size(870, 28)
$status.Anchor = 'Top,Left,Right'
$status.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($status)

function Set-Status($text, $kind) {
    $status.Text = $text
    $status.ForeColor = switch ($kind) { 'ok' { $ThGreenText } 'fout' { $ThRed } default { $ThDim } }
}

$btnUpdate = New-Object System.Windows.Forms.Button
$btnUpdate.Size = New-Object System.Drawing.Size(360, 32); $btnUpdate.Location = New-Object System.Drawing.Point(522, 6)
$btnUpdate.Anchor = 'Top,Right'; $btnUpdate.Visible = $false; $btnUpdate.FlatStyle = 'Flat'
$btnUpdate.BackColor = [System.Drawing.Color]::FromArgb(232, 190, 92); $btnUpdate.ForeColor = [System.Drawing.Color]::FromArgb(20, 14, 8)
$btnUpdate.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(196, 146, 48)
$btnUpdate.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold); $btnUpdate.Cursor = 'Hand'
$btnUpdate.add_Click({ if ($script:UpdateAvailable) { Do-Update $script:UpdateAvailable } })
$form.Controls.Add($btnUpdate)

$updTimer = New-Object System.Windows.Forms.Timer
$updTimer.Interval = 5 * 60 * 1000   # elke 5 minuten kijken of er een nieuwe versie is
$updTimer.add_Tick({ if (-not $script:UpdateAvailable) { Check-Update $false } })

$btnStart = New-Object System.Windows.Forms.Button
$btnStart.Location = New-Object System.Drawing.Point(12, 46); $btnStart.Size = New-Object System.Drawing.Size(110, 30)
$form.Controls.Add($btnStart)

$btnTest = New-Object System.Windows.Forms.Button
$btnTest.Text = 'Testlabel'
$btnTest.Location = New-Object System.Drawing.Point(130, 46); $btnTest.Size = New-Object System.Drawing.Size(95, 30)
$form.Controls.Add($btnTest)

$lblPrinter = New-Object System.Windows.Forms.Label
$lblPrinter.Text = 'Printer:'
$btnCal = New-Object System.Windows.Forms.Button
$btnCal.Text = 'Instellingen'
$btnCal.Location = New-Object System.Drawing.Point(233, 46); $btnCal.Size = New-Object System.Drawing.Size(130, 30)
$form.Controls.Add($btnCal)

$lblPrinter.Location = New-Object System.Drawing.Point(374, 52); $lblPrinter.AutoSize = $true
$form.Controls.Add($lblPrinter)

$cmbPrinter = New-Object System.Windows.Forms.ComboBox
$cmbPrinter.DropDownStyle = 'DropDownList'
$cmbPrinter.Location = New-Object System.Drawing.Point(428, 49); $cmbPrinter.Size = New-Object System.Drawing.Size(230, 28)
foreach ($p in [System.Drawing.Printing.PrinterSettings]::InstalledPrinters) { [void]$cmbPrinter.Items.Add($p) }
$form.Controls.Add($cmbPrinter)

$chkShows = New-Object System.Windows.Forms.CheckBox
$chkShows.Text = 'Alleen verkopen uit live shows'
$chkShows.Location = New-Object System.Drawing.Point(670, 42); $chkShows.AutoSize = $true
$chkShows.Checked = [bool]$script:Config.OnlyShows
$form.Controls.Add($chkShows)

$chkBuyer = New-Object System.Windows.Forms.CheckBox
$chkBuyer.Text = 'Breaks: 1 sticker per koper per break'
$chkBuyer.Location = New-Object System.Drawing.Point(670, 64); $chkBuyer.AutoSize = $true
$chkBuyer.Checked = [bool]$script:Config.PerBuyer
$form.Controls.Add($chkBuyer)

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Location = New-Object System.Drawing.Point(12, 92)
$tabs.Size = New-Object System.Drawing.Size(870, 374)
$tabs.Anchor = 'Top,Bottom,Left,Right'
$tabSales = New-Object System.Windows.Forms.TabPage; $tabSales.Text = 'Verkopen'
$tabBuyers = New-Object System.Windows.Forms.TabPage; $tabBuyers.Text = 'Kopers deze show'
[void]$tabs.TabPages.Add($tabSales); [void]$tabs.TabPages.Add($tabBuyers)
$form.Controls.Add($tabs)

$list = New-Object System.Windows.Forms.ListView
$list.View = 'Details'; $list.FullRowSelect = $true; $list.GridLines = $true
$list.Dock = 'Fill'
[void]$list.Columns.Add('Tijd', 70)
[void]$list.Columns.Add('Koper', 160)
[void]$list.Columns.Add('Product', 360)
[void]$list.Columns.Add('Bestelnr.', 110)
[void]$list.Columns.Add('Status', 100)
$tabSales.Controls.Add($list)

$listB = New-Object System.Windows.Forms.ListView
$listB.View = 'Details'; $listB.FullRowSelect = $true; $listB.GridLines = $true; $listB.MultiSelect = $false
$listB.Dock = 'Fill'
$listB.Font = New-Object System.Drawing.Font('Segoe UI', 11)
[void]$listB.Columns.Add('Koper', 260)
[void]$listB.Columns.Add('Aankopen', 100)
[void]$listB.Columns.Add('Stickers geprint', 140)
[void]$listB.Columns.Add('Bestelnr. (eerste)', 160)
[void]$listB.Columns.Add('Laatste aankoop', 130)
$pnlB = New-Object System.Windows.Forms.Panel
$pnlB.Dock = 'Top'; $pnlB.Height = 44
$btnExtra = New-Object System.Windows.Forms.Button
$btnExtra.Text = 'Extra sticker printen'
$btnExtra.Location = New-Object System.Drawing.Point(6, 7); $btnExtra.Size = New-Object System.Drawing.Size(170, 30)
$pnlB.Controls.Add($btnExtra)
$lblB = New-Object System.Windows.Forms.Label
$lblB.Text = 'Meeste aankopen bovenaan. Klik een koper aan en druk op de knop, of dubbelklik op de koper.'
$lblB.Location = New-Object System.Drawing.Point(186, 13); $lblB.AutoSize = $true
$pnlB.Controls.Add($lblB)
$tabBuyers.Controls.Add($listB)
$tabBuyers.Controls.Add($pnlB)

function Refresh-Buyers {
    try { Refresh-BuyersInner } catch { Write-Log "Kopers-lijst bijwerken mislukt: $_" }
}
function Refresh-BuyersInner {
    $selKey = $null
    if ($listB.SelectedItems.Count -gt 0) { $selKey = $listB.SelectedItems[0].Tag.Key }
    $listB.BeginUpdate()
    $listB.Items.Clear()
    $rows = @($script:Buyers.Values | Where-Object { $_.ShowId -eq $script:CurrentShow } |
        Sort-Object -Property @{ Expression = { [int]$_.Aankopen }; Descending = $true }, @{ Expression = { [string]$_.LastTime }; Descending = $true })
    foreach ($b in $rows) {
        $it = New-Object System.Windows.Forms.ListViewItem([string]$b.Buyer)
        [void]$it.SubItems.Add([string]$b.Aankopen)
        [void]$it.SubItems.Add([string]$b.Stickers)
        [void]$it.SubItems.Add([string]$b.EersteOrder)
        $t = ''; try { $t = ([DateTime]::Parse([string]$b.LastTime)).ToString('HH:mm:ss') } catch {}
        [void]$it.SubItems.Add($t)
        $it.Tag = $b
        if ([int]$b.Aankopen -gt [int]$b.Stickers) { $it.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold) }
        [void]$listB.Items.Add($it)
        if ($selKey -and $b.Key -eq $selKey) { $it.Selected = $true }
    }
    $listB.EndUpdate()
    $tabBuyers.Text = "Kopers deze show ($($rows.Count))"
}

function Print-Extra {
    if ($listB.SelectedItems.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Klik eerst een koper aan.', 'Extra sticker') | Out-Null; return }
    $b = $listB.SelectedItems[0].Tag
    $d = [pscustomobject]@{ OrderId = [string]$b.EersteOrder; Buyer = [string]$b.Buyer; Product = '(extra sticker)'; Price = ''; Time = (Get-Date) }
    try {
        Print-Label $d
        $b.Stickers = [int]$b.Stickers + 1
        Save-Buyers; Refresh-Buyers
        Add-Row $d 'Extra sticker'
    } catch { [System.Windows.Forms.MessageBox]::Show("Printen mislukt: $($_.Exception.Message)", 'Fout') | Out-Null }
}
$btnExtra.add_Click({ Print-Extra })
$listB.add_DoubleClick({ Print-Extra })

$btnReprint = New-Object System.Windows.Forms.Button
$btnReprint.Text = 'Herprint geselecteerde'
$btnReprint.Location = New-Object System.Drawing.Point(12, 475); $btnReprint.Size = New-Object System.Drawing.Size(170, 30)
$btnReprint.Anchor = 'Bottom,Left'
$form.Controls.Add($btnReprint)

$btnToken = New-Object System.Windows.Forms.Button
$btnToken.Text = 'API-sleutel wijzigen'
$btnToken.Location = New-Object System.Drawing.Point(190, 475); $btnToken.Size = New-Object System.Drawing.Size(150, 30); $btnToken.Visible = $false
$btnToken.Anchor = 'Bottom,Left'
$form.Controls.Add($btnToken)

$btnLog = New-Object System.Windows.Forms.Button
$btnLog.Text = 'Logbestand'
$btnLog.Location = New-Object System.Drawing.Point(348, 475); $btnLog.Size = New-Object System.Drawing.Size(100, 30); $btnLog.Visible = $false
$btnLog.Anchor = 'Bottom,Left'
$form.Controls.Add($btnLog)

$btnLogo = New-Object System.Windows.Forms.Button
$btnLogo.Text = 'Logo kiezen'
$btnLogo.Location = New-Object System.Drawing.Point(456, 475); $btnLogo.Size = New-Object System.Drawing.Size(105, 30); $btnLogo.Visible = $false
$btnLogo.Anchor = 'Bottom,Left'
$form.Controls.Add($btnLogo)

$btnNoLogo = New-Object System.Windows.Forms.Button
$btnNoLogo.Text = 'Logo weghalen'
$btnNoLogo.Location = New-Object System.Drawing.Point(569, 475); $btnNoLogo.Size = New-Object System.Drawing.Size(115, 30); $btnNoLogo.Visible = $false
$btnNoLogo.Anchor = 'Bottom,Left'
$form.Controls.Add($btnNoLogo)

$btnHelp = New-Object System.Windows.Forms.Button
$btnHelp.Text = 'Uitleg'
$btnHelp.Location = New-Object System.Drawing.Point(318, 475); $btnHelp.Size = New-Object System.Drawing.Size(90, 30)
$btnCustom = New-Object System.Windows.Forms.Button
$btnCustom.Text = 'Eigen sticker typen'
$btnCustom.Location = New-Object System.Drawing.Point(416, 475); $btnCustom.Size = New-Object System.Drawing.Size(150, 30)
$btnCustom.Anchor = 'Bottom,Left'
$form.Controls.Add($btnCustom)

$btnNewBreak = New-Object System.Windows.Forms.Button
$btnNewBreak.Text = 'Nieuwe break'
$btnNewBreak.Location = New-Object System.Drawing.Point(190, 475); $btnNewBreak.Size = New-Object System.Drawing.Size(120, 30)
$btnNewBreak.Anchor = 'Bottom,Left'
$btnNewBreak.add_Click({
    $script:Config.BreakRound = [int]$script:Config.BreakRound + 1; Save-Config
    Set-Status 'Nieuwe break gestart: elke koper krijgt weer 1 sticker.' 'ok'
})
$form.Controls.Add($btnNewBreak)
$btnHelp.Anchor = 'Bottom,Left'
$form.Controls.Add($btnHelp)

function Add-Row($d, $st) {
    $it = New-Object System.Windows.Forms.ListViewItem($d.Time.ToString('HH:mm:ss'))
    [void]$it.SubItems.Add($d.Buyer)
    [void]$it.SubItems.Add($d.Product)
    [void]$it.SubItems.Add($d.OrderId)
    [void]$it.SubItems.Add($st)
    $it.Tag = $d
    if ($st -eq 'FOUT') { $it.ForeColor = $ThRed }
    if ($st -eq 'Zelfde koper') { $it.ForeColor = [System.Drawing.Color]::FromArgb(130, 120, 110) }
    $list.Items.Insert(0, $it) | Out-Null
}

$script:WaitShown = New-Object 'System.Collections.Generic.HashSet[string]'
function Add-WaitRow($o, $reason) {
    $key = "$($o.id)|$reason|$($o.status)"
    if (-not $script:WaitShown.Add($key)) { return }
    $nm = '(nog geen naam)'
    if ($o.buyer -and $o.buyer.username) { $nm = '@' + $o.buyer.username }
    Write-Log ("Wacht: order {0} status={1} naam={2} show={3} reden={4}" -f $o.id, $o.status, $nm, $o.show_id, $reason)
    $it = New-Object System.Windows.Forms.ListViewItem((Get-Date).ToString('HH:mm:ss'))
    [void]$it.SubItems.Add($nm)
    [void]$it.SubItems.Add("(wacht: $reason)")
    [void]$it.SubItems.Add([string]$o.id)
    [void]$it.SubItems.Add("Wacht ($($o.status))")
    $it.ForeColor = [System.Drawing.Color]::DarkOrange
    $list.Items.Insert(0, $it) | Out-Null
}

function Update-StartButton {
    if ($script:Running) { $btnStart.Text = 'Pauze' } else { $btnStart.Text = 'Start' }
}

# Printer kiezen: opgeslagen keuze, anders eerste DYMO
if ($script:Config.Printer -and $cmbPrinter.Items.Contains($script:Config.Printer)) {
    $cmbPrinter.SelectedItem = $script:Config.Printer
} else {
    foreach ($p in $cmbPrinter.Items) { if ($p -match 'DYMO') { $cmbPrinter.SelectedItem = $p; break } }
    if ($cmbPrinter.SelectedItem) { $script:Config.Printer = [string]$cmbPrinter.SelectedItem; Save-Config }
}

function Ask-Token {
    $t = [Microsoft.VisualBasic.Interaction]::InputBox(
        "Plak hier je Whatnot API-sleutel.`n`nAanmaken: whatnot.com/dashboard/developer`nVink aan: Bestellingen lezen, Klanten lezen,`nen voor flashsales ook Voorraad lezen + Voorraad schrijven.",
        'Whatnot API-sleutel', '')
    $t = $t.Trim()
    if (-not $t) { return $false }
    Set-Token $t
    try {
        [void](Invoke-Whatnot '/orders?limit=1')
        [System.Windows.Forms.MessageBox]::Show('Sleutel werkt! De stickerprinter staat aan.', 'Gelukt') | Out-Null
        return $true
    } catch {
        $code = Get-HttpCode $_
        if ($code -eq 401 -or $code -eq 403) {
            [System.Windows.Forms.MessageBox]::Show("Whatnot accepteert deze sleutel niet (code $code). Controleer of hij klopt en of Bestellingen lezen en Klanten lezen zijn aangevinkt.", 'Sleutel werkt niet') | Out-Null
        } else {
            [System.Windows.Forms.MessageBox]::Show("Kon Whatnot niet bereiken: $($_.Exception.Message)", 'Geen verbinding') | Out-Null
        }
        return $false
    }
}

# ---------- Controleren op nieuwe verkopen ----------
function Poll {
    if ($script:Busy -or -not $script:Running) { return }
    $script:Busy = $true
    try {
        $orders = @((Invoke-Whatnot '/orders?limit=25').data)

        if ($script:FirstRun) {
            # Eerste keer ooit: alle bestaande orders overslaan, alleen nieuwe printen
            foreach ($o in $orders) { [void]$script:Seen.Add([string]$o.id) }
            Save-Seen
            $script:Config.InstallTime = [DateTime]::UtcNow.ToString('o'); Save-Config
            $script:FirstRun = $false
            Set-Status 'Verbonden. Wacht op nieuwe verkopen...' 'ok'
            return
        }

        # Orders die nog op betaling wachten opnieuw ophalen als ze niet meer in de laatste 25 staan
        $byId = @{}
        foreach ($o in $orders) { $byId[[string]$o.id] = $o }
        foreach ($pendId in @($script:Pending.Keys)) {
            if ($byId.ContainsKey($pendId)) { continue }
            if ($script:Pending[$pendId] -lt (Get-Date).AddHours(-24)) { $script:Pending.Remove($pendId); [void]$script:Seen.Add($pendId); continue }
            try {
                $r = Invoke-Whatnot "/orders/$pendId"
                $oo = if ($r.data) { $r.data } else { $r }
                if ($oo.id) { $byId[[string]$oo.id] = $oo }
            } catch { Write-Log "Order $pendId opnieuw ophalen mislukt: $_" }
        }

        $new = @()
        $paidCount = 0; $namedCount = 0
        foreach ($o in $byId.Values) {
            if (@('pending_fulfillment','completed') -contains $o.status) { $paidCount++ }
            if ($o.buyer -and $o.buyer.username) { $namedCount++ }
        }
        # Geen enkele order heeft een naam? Dan mist de sleutel waarschijnlijk 'Klanten lezen'
        $script:BuyerMissing = ($paidCount -ge 2 -and $namedCount -eq 0)
        foreach ($o in $byId.Values) {
            $id = [string]$o.id
            if ($script:Seen.Contains($id)) { continue }
            if (@('cancelled','failed') -contains $o.status) {
                # Geannuleerd of betaling mislukt: nooit printen
                if ($script:Pending.ContainsKey($id)) { $script:Pending.Remove($id) }
                [void]$script:Seen.Add($id); continue
            }
            if ($script:Config.RequirePaid) {
                if (@('pending_fulfillment','completed') -notcontains $o.status) {
                    # Nog niet betaald: onthouden en later opnieuw bekijken
                    if (-not $script:Pending.ContainsKey($id)) { $script:Pending[$id] = Get-Date }
                    Add-WaitRow $o 'nog niet betaald'
                    continue
                }
                if (-not ($o.buyer -and $o.buyer.username)) {
                    # Pas printen als de order in Whatnot volledig is, met de naam van de koper erbij
                    if (-not $script:Pending.ContainsKey($id)) { $script:Pending[$id] = Get-Date }
                    Add-WaitRow $o 'nog geen naam'
                    continue
                }
            }
            if ($script:Pending.ContainsKey($id)) { $script:Pending.Remove($id) }
            $new += $o
        }
        if ($chkShows.Checked) { $new = @($new | Where-Object { $_.show_id }) }
        # Extra slot: nooit iets printen dat besteld is voor de installatie
        $cutoff = Get-InstallTime
        if ($cutoff) {
            $cutoff = $cutoff.AddMinutes(-2)
            $tooOld = @($new | Where-Object { $t = Get-UtcTime $_.created_at; $t -and $t -lt $cutoff })
            foreach ($o in $tooOld) { [void]$script:Seen.Add([string]$o.id) }
            $new = @($new | Where-Object { $t = Get-UtcTime $_.created_at; -not ($t -and $t -lt $cutoff) })
        }
        # Oudste eerst, zodat de stickers op volgorde komen
        $new = @($new | Sort-Object -Property @{ Expression = { $t = Get-UtcTime $_.created_at; if ($t) { $t } else { [DateTime]::MaxValue } } })

        $printError = $false
        foreach ($o in $new) {
            $data = New-LabelData $o
            # Giveaway gewonnen? Dan krijgt de winnaar een eigen effect in de banner
            $isGa = Test-IsGiveaway $o $data
            if ($isGa) {
                Write-Log ("Giveaway-order {0}: {1} | {2}" -f $o.id, $data.Buyer, (@($data.Titles) -join ' / '))
                if ($o.buyer -and $o.buyer.username) { Set-Winner $data.Buyer (Get-GiveawayPrize $data) }
                # Giftcard: niets te verpakken, dus geen label en niet in de wachtrij
                if (Test-IsGiftcard $data) {
                    Add-Row $data 'Giftcard (geen label)'
                    [void]$script:Seen.Add([string]$o.id)
                    continue
                }
            }
            # Break-spots (het woord 'break' in de titel): geen label en niet in de wachtrij,
            # die worden na de break uit de overlay gehaald. Giveaways en gewone shop-aankopen wel.
            if (-not $isGa -and $script:Config.SkipBreaks -and ((@($data.Titles) -join ' ') -match '(?i)break')) {
                Add-Row $data 'Break (geen label)'
                Write-Log ("Break-aankoop overgeslagen: order {0} ({1}) {2}" -f $data.OrderId, $data.Buyer, (@($data.Titles) -join ' / '))
                [void]$script:Seen.Add([string]$o.id)
                continue
            }
            # SINGLE SHOW-modus: 1 label per koper per show, meteen printen, niet in de wachtrij / geen effecten
            if ($script:Config.SingleMode) {
                $sk = $null
                if ($o.buyer -and $o.buyer.username) { $sk = ("S|{0}|{1}" -f $(if ($o.show_id) { $o.show_id } else { (Get-Date).ToString('yyyyMMdd') }), $o.buyer.username).ToLower() }
                # Ook als de koper eerder in deze show al een label kreeg (voordat de modus aanging)
                if ($sk -and -not $script:Seen.Contains($sk) -and $o.show_id) {
                    $bk = ("B|{0}|{1}" -f $o.show_id, $o.buyer.username).ToLower()
                    if ($script:Buyers.ContainsKey($bk) -and [int]$script:Buyers[$bk].Stickers -gt 0) { [void]$script:Seen.Add($sk) }
                }
                if ($sk -and $script:Seen.Contains($sk)) {
                    Add-Row $data 'Zelfde koper (single show)'
                    Update-BuyerOnly $o $data $false
                    [void]$script:Seen.Add([string]$o.id)
                    continue
                }
                try {
                    Print-Label $data
                    Write-Log ("Sticker geprint (single show): order {0} ({1})" -f $data.OrderId, $data.Buyer)
                    Add-Row $data 'Geprint (single show)'
                    Update-BuyerOnly $o $data $true
                    if ($sk) { [void]$script:Seen.Add($sk) }
                } catch {
                    Add-Row $data 'FOUT'
                    Update-BuyerOnly $o $data $false
                    Write-Log "Printen mislukt voor order $($o.id): $_"
                    Set-Status "Printen mislukt: $($_.Exception.Message)" 'fout'
                    $printError = $true
                }
                [void]$script:Seen.Add([string]$o.id)
                continue
            }
            # Zelfde koper in dezelfde show (bijv. meerdere spots in een break): geen extra sticker
            $bkey = $null
            if ($chkBuyer.Checked -and $data.IsBreak -and $o.show_id -and $o.buyer -and $o.buyer.username) { $bkey = ("B|{0}|{1}|{2}|{3}" -f $o.show_id, $script:Config.BreakRound, $data.BreakId, $o.buyer.username).ToLower() }
            if ($bkey -and $script:Seen.Contains($bkey)) {
                Add-Row $data 'Zelfde koper'
                $data | Add-Member -NotePropertyName NoLabel -NotePropertyValue $true -Force
                Update-Buyer $o $data $false
                [void]$script:Seen.Add([string]$o.id)
                continue
            }
            if ($bkey) { [void]$script:Seen.Add($bkey) }
            if ($script:Config.PrintMode -eq 'queue') {
                # Label komt pas als deze koper aan de beurt is (knop Volgende)
                Add-Row $data 'In wachtrij'
                Update-Buyer $o $data $false
                [void]$script:Seen.Add([string]$o.id)
                continue
            }
            try {
                Print-Label $data
                Write-Log ("Sticker geprint: order {0} ({1}) [proces {2}]" -f $data.OrderId, $data.Buyer, $PID)
                if ($data.IsBreak) { Add-Row $data 'Geprint (break)' } else { Add-Row $data 'Geprint' }
                Update-Buyer $o $data $true
            } catch {
                Add-Row $data 'FOUT'
                Update-Buyer $o $data $false
                Write-Log "Printen mislukt voor order $($o.id): $_"
                Set-Status "Printen mislukt: $($_.Exception.Message)" 'fout'
                $printError = $true
            }
            [void]$script:Seen.Add([string]$o.id)
        }
        if ($new.Count -gt 0) { Save-Seen; Save-Buyers; Refresh-Buyers }

        if ($script:BuyerMissing) {
            Set-Status 'Koper ontbreekt: maak een sleutel met ook Klanten lezen aangevinkt.' 'fout'
        } elseif (-not $printError) {
            $wait = ''
            if ($script:Pending.Count -gt 0) { $wait = " $($script:Pending.Count) order(s) wachten op betaling/naam." }
            Set-Status ("Actief - laatste check {0}. Wacht op verkopen...{1}" -f (Get-Date -Format 'HH:mm:ss'), $wait) 'ok'
        }
    } catch {
        $code = Get-HttpCode $_
        if ($_.Exception.Message -eq 'GEEN_SLEUTEL') {
            Set-Status 'Geen API-sleutel ingesteld. Ga naar Instellingen > "API-sleutel wijzigen".' 'fout'
            $script:Running = $false; Update-StartButton
        } elseif ($code -eq 401 -or $code -eq 403) {
            Set-Status "Whatnot weigert de sleutel (code $code). Controleer sleutel en rechten." 'fout'
            $script:Running = $false; Update-StartButton
        } else {
            Set-Status ("Geen verbinding met Whatnot ({0}), ik probeer het opnieuw..." -f (Get-Date -Format 'HH:mm:ss')) 'fout'
            Write-Log "Poll fout: $_"
        }
    } finally { $script:Busy = $false }
}

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = [int]([Math]::Max(3, [int]$script:Config.IntervalSec) * 1000)
$timer.add_Tick({ Poll })

# ==========================================================
#  FLASHSALES (v2.3)
#  Prijzen tijdelijk verlagen via de Whatnot API en na afloop
#  automatisch terugzetten. Een gestarte flashsale loopt altijd
#  tot het einde (geen stopknop), net als in Whatnot.
# ==========================================================
$FlashProductsPath = Join-Path $DataDir 'flash_producten.json'
$FlashPresetsPath  = Join-Path $DataDir 'flash_presets.json'
$FlashLastPath     = Join-Path $DataDir 'flash_laatste.json'
$FlashActivePath   = Join-Path $DataDir 'flash_actief.json'
$FlashBannerPath   = Join-Path $DataDir 'flash_banner.txt'
$FlashMinutes      = @(5, 10, 15, 20, 30, 60, 90, 120)
$FlashMaxDiscount  = 35
$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$Nl  = [System.Globalization.CultureInfo]::GetCultureInfo('nl-NL')

$script:FlashCentsMode = $false
$script:FlashActive = $null
$script:FlashMinutesSel = 15
$script:FlashNextRetry = [DateTime]::MinValue
$script:FlashLoading = $false
$script:FlashUiLocked = $null

function Invoke-WhatnotSend($method, $path, $bodyObj) {
    $token = Get-Token
    if (-not $token) { throw 'GEEN_SLEUTEL' }
    $json = $bodyObj | ConvertTo-Json -Depth 8 -Compress
    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
    $resp = Invoke-WebRequest -Uri ($ApiBase + $path) -Method $method -Headers @{ Authorization = "Bearer $token" } -ContentType 'application/json' -Body $bytes -UseBasicParsing -TimeoutSec 20
    $text = [Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray())
    if (-not $text) { return $null }
    return ($text | ConvertFrom-Json)
}

# ---------- Bedragen ----------
function Amount-ToDec($s) {
    $s = [string]$s
    if ($script:FlashCentsMode -and $s -notmatch '\.') { return ([decimal]::Parse($s, $Inv) / 100) }
    return [decimal]::Parse($s, $Inv)
}
function Dec-ToAmount([decimal]$d) {
    if ($script:FlashCentsMode) { return [string][int][Math]::Round($d * 100) }
    return $d.ToString('0.00', $Inv)
}
function Fmt-Eur([decimal]$d) { return "$Euro " + $d.ToString('0.00', $Nl) }
function Parse-UserPrice($txt) {
    $t = ([string]$txt) -replace [regex]::Escape($Euro), '' -replace '\s', ''
    if (-not $t) { return $null }
    $t = $t -replace ',', '.'
    if (($t.ToCharArray() | Where-Object { $_ -eq '.' }).Count -gt 1) { return $null }
    $d = [decimal]0
    if ([decimal]::TryParse($t, [System.Globalization.NumberStyles]::Number, $Inv, [ref]$d)) { return [Math]::Round($d, 2) }
    return $null
}
function Detect-CentsMode($amounts) {
    # Whatnot geeft prijzen als tekst. Staat er een punt in (bijv. "6.99") dan zijn het euro's,
    # anders centen (bijv. "699").
    # Praktijk: Whatnot geeft hele euro's zonder punt (bijv. "950" = 950 euro), dus nooit centen.
    return $false
}

# ---------- Bestanden ----------
function Save-JsonFile($path, $obj) {
    $tmp = "$path.tmp"
    ConvertTo-Json -InputObject $obj -Depth 8 | Set-Content -Path $tmp -Encoding UTF8
    Move-Item -Path $tmp -Destination $path -Force
}
function Load-JsonFile($path) {
    if (-not (Test-Path $path)) { return $null }
    try { $raw = Get-Content $path -Raw -Encoding UTF8; if ($raw -and $raw.Trim()) { return ($raw | ConvertFrom-Json) } } catch { Write-Log "Bestand $path onleesbaar: $_" }
    return $null
}
function Write-Banner($text) {
    try { [System.IO.File]::WriteAllText($FlashBannerPath, [string]$text, (New-Object System.Text.UTF8Encoding($false))) } catch {}
}

# ---------- Tabblad ----------
$tabFlash = New-Object System.Windows.Forms.TabPage; $tabFlash.Text = 'Flashsales'
[void]$tabs.TabPages.Add($tabFlash)

$pnlFR = New-Object System.Windows.Forms.Panel
$pnlFR.Dock = 'Right'; $pnlFR.Width = 270; $pnlFR.Padding = New-Object System.Windows.Forms.Padding(8, 4, 4, 4)
$pnlFL = New-Object System.Windows.Forms.Panel
$pnlFL.Dock = 'Fill'

$pnlFTop = New-Object System.Windows.Forms.Panel
$pnlFTop.Dock = 'Top'; $pnlFTop.Height = 38
$lblFZoek = New-Object System.Windows.Forms.Label; $lblFZoek.Text = 'Zoek:'; $lblFZoek.Location = New-Object System.Drawing.Point(4, 10); $lblFZoek.AutoSize = $true
$txtFZoek = New-Object System.Windows.Forms.TextBox; $txtFZoek.Location = New-Object System.Drawing.Point(48, 7); $txtFZoek.Size = New-Object System.Drawing.Size(150, 26)
$btnFLoad = New-Object System.Windows.Forms.Button; $btnFLoad.Text = 'Producten verversen'; $btnFLoad.Location = New-Object System.Drawing.Point(206, 5); $btnFLoad.Size = New-Object System.Drawing.Size(150, 28)
$lblFPreset = New-Object System.Windows.Forms.Label; $lblFPreset.Text = 'Preset:'; $lblFPreset.Location = New-Object System.Drawing.Point(364, 10); $lblFPreset.AutoSize = $true
$cmbFPreset = New-Object System.Windows.Forms.ComboBox; $cmbFPreset.DropDownStyle = 'DropDownList'; $cmbFPreset.Location = New-Object System.Drawing.Point(414, 7); $cmbFPreset.Size = New-Object System.Drawing.Size(160, 26)
$lblFSet = New-Object System.Windows.Forms.Label; $lblFSet.Text = 'Set:'; $lblFSet.Location = New-Object System.Drawing.Point(4, 46); $lblFSet.AutoSize = $true
$cmbFSet = New-Object System.Windows.Forms.ComboBox; $cmbFSet.DropDownStyle = 'DropDownList'; $cmbFSet.Location = New-Object System.Drawing.Point(48, 43); $cmbFSet.Size = New-Object System.Drawing.Size(210, 26)
$btnFSet = New-Object System.Windows.Forms.Button; $btnFSet.Text = 'Hele set aanvinken'; $btnFSet.Location = New-Object System.Drawing.Point(266, 41); $btnFSet.Size = New-Object System.Drawing.Size(150, 28)
$btnFSetEdit = New-Object System.Windows.Forms.Button; $btnFSetEdit.Text = 'Sets bewerken'; $btnFSetEdit.Location = New-Object System.Drawing.Point(422, 41); $btnFSetEdit.Size = New-Object System.Drawing.Size(110, 28)
$pnlFTop.Height = 76
$pnlFTop.Controls.AddRange(@($lblFZoek, $txtFZoek, $btnFLoad, $lblFPreset, $cmbFPreset, $lblFSet, $cmbFSet, $btnFSet, $btnFSetEdit))

$pnlFBot = New-Object System.Windows.Forms.Panel
$pnlFBot.Dock = 'Bottom'; $pnlFBot.Height = 40
$btnFSavePreset = New-Object System.Windows.Forms.Button; $btnFSavePreset.Text = 'Opslaan als preset'; $btnFSavePreset.Location = New-Object System.Drawing.Point(4, 6); $btnFSavePreset.Size = New-Object System.Drawing.Size(140, 28)
$btnFDelPreset = New-Object System.Windows.Forms.Button; $btnFDelPreset.Text = 'Preset verwijderen'; $btnFDelPreset.Location = New-Object System.Drawing.Point(150, 6); $btnFDelPreset.Size = New-Object System.Drawing.Size(140, 28)
$btnFClear = New-Object System.Windows.Forms.Button; $btnFClear.Text = 'Alles leegmaken'; $btnFClear.Location = New-Object System.Drawing.Point(296, 6); $btnFClear.Size = New-Object System.Drawing.Size(120, 28)
$pnlFBot.Controls.AddRange(@($btnFSavePreset, $btnFDelPreset, $btnFClear))

$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock = 'Fill'
$grid.AllowUserToAddRows = $false; $grid.AllowUserToDeleteRows = $false; $grid.AllowUserToResizeRows = $false
$grid.RowHeadersVisible = $false; $grid.SelectionMode = 'CellSelect'; $grid.MultiSelect = $false
$grid.BackgroundColor = [System.Drawing.Color]::White
$grid.EditMode = 'EditOnEnter'
$colChk = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn; $colChk.Name = 'Sel'; $colChk.HeaderText = ''; $colChk.Width = 30
[void]$grid.Columns.Add($colChk)
foreach ($c in @(@('Product', 250, $true), @('Normaal', 85, $true), @('Flash', 85, $false), @('Korting', 70, $true), @('Voorraad', 70, $true))) {
    $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col.Name = $c[0]; $col.Width = $c[1]; $col.ReadOnly = $c[2]; $col.SortMode = 'NotSortable'
    $col.HeaderText = switch ($c[0]) { 'Normaal' { 'Normale prijs' } 'Flash' { 'Flashprijs' } default { $c[0] } }
    [void]$grid.Columns.Add($col)
}
$grid.Columns['Product'].AutoSizeMode = 'Fill'
$grid.Columns['Flash'].DefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$grid.Columns['Flash'].DefaultCellStyle.ForeColor = $ThGreenText
$grid.Columns['Flash'].DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(42, 33, 18)

$pnlFL.Controls.Add($grid)
$pnlFL.Controls.Add($pnlFTop)
$pnlFL.Controls.Add($pnlFBot)

# Rechterkant: aftelklok, duur, knoppen
$lblFClock = New-Object System.Windows.Forms.Label
$lblFClock.Dock = 'Top'; $lblFClock.Height = 92; $lblFClock.TextAlign = 'MiddleCenter'
$lblFClock.BackColor = [System.Drawing.Color]::FromArgb(16, 16, 16); $lblFClock.ForeColor = [System.Drawing.Color]::White
$lblFClock.Font = New-Object System.Drawing.Font('Segoe UI', 26, [System.Drawing.FontStyle]::Bold)
$lblFInfo = New-Object System.Windows.Forms.Label
$lblFInfo.Dock = 'Top'; $lblFInfo.Height = 26; $lblFInfo.TextAlign = 'MiddleCenter'
$lblFInfo.BackColor = [System.Drawing.Color]::FromArgb(16, 16, 16); $lblFInfo.ForeColor = [System.Drawing.Color]::FromArgb(244, 180, 0)
$lblFInfo.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)

$lblFDur = New-Object System.Windows.Forms.Label; $lblFDur.Text = 'Duur (minuten):'; $lblFDur.Dock = 'Top'; $lblFDur.Height = 26; $lblFDur.TextAlign = 'BottomLeft'
$flowDur = New-Object System.Windows.Forms.FlowLayoutPanel; $flowDur.Dock = 'Top'; $flowDur.Height = 72
$script:DurButtons = @()
foreach ($m in $FlashMinutes) {
    $rb = New-Object System.Windows.Forms.RadioButton
    $rb.Appearance = 'Button'; $rb.TextAlign = 'MiddleCenter'; $rb.Text = [string]$m; $rb.Tag = $m
    $rb.Size = New-Object System.Drawing.Size(58, 30); $rb.Margin = New-Object System.Windows.Forms.Padding(2)
    $rb.FlatStyle = 'Flat'
    $rb.add_CheckedChanged({
        param($s, $e)
        if ($s.Checked) { $script:FlashMinutesSel = [int]$s.Tag; $s.BackColor = $ThGreen; $s.ForeColor = [System.Drawing.Color]::White; Update-FlashPanel }
        else { $s.BackColor = $ThDark; $s.ForeColor = $ThText }
    })
    $flowDur.Controls.Add($rb)
    $script:DurButtons += $rb
}
$spacer1 = New-Object System.Windows.Forms.Label; $spacer1.Dock = 'Top'; $spacer1.Height = 8
$btnFRepeat = New-Object System.Windows.Forms.Button
$btnFRepeat.Dock = 'Top'; $btnFRepeat.Height = 48
$btnFRepeat.BackColor = [System.Drawing.Color]::FromArgb(58, 45, 24)
$spacer2 = New-Object System.Windows.Forms.Label; $spacer2.Dock = 'Top'; $spacer2.Height = 6
$btnFStart = New-Object System.Windows.Forms.Button
$btnFStart.Dock = 'Top'; $btnFStart.Height = 40; $btnFStart.Text = 'Start flashsale'
$btnFStart.BackColor = $ThGreen; $btnFStart.ForeColor = [System.Drawing.Color]::White
$btnFStart.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$lblFNote = New-Object System.Windows.Forms.Label
$lblFNote.Dock = 'Top'; $lblFNote.Height = 54; $lblFNote.ForeColor = $ThDim
$lblFNote.Text = "Na Start ligt alles vast: de flashsale loopt altijd tot het einde. Daarna gaan de prijzen vanzelf terug."
# Dock=Top stapelt van onder naar boven: laatst toegevoegde staat bovenaan
$pnlFR.Controls.AddRange(@($lblFNote, $btnFStart, $spacer2, $btnFRepeat, $spacer1, $flowDur, $lblFDur, $lblFInfo, $lblFClock))

$tabFlash.Controls.Add($pnlFL)
$tabFlash.Controls.Add($pnlFR)

# ---------- Producten laden ----------
function Fill-FlashGrid($items) {
    $grid.Rows.Clear()
    foreach ($p in $items) {
        $i = $grid.Rows.Add()
        $r = $grid.Rows[$i]
        $r.Cells['Sel'].Value = $false
        $r.Cells['Product'].Value = [string]$p.Title
        $r.Cells['Normaal'].Value = Fmt-Eur (Amount-ToDec $p.Amount)
        $r.Cells['Flash'].Value = ''
        $r.Cells['Korting'].Value = ''
        $r.Cells['Voorraad'].Value = [string]$p.Qty
        $r.Tag = $p
    }
    Apply-FlashFilter
    Refresh-SetCombo
}
function Load-FlashProducts([bool]$fromApi) {
    if (-not $fromApi) {
        $cache = Load-JsonFile $FlashProductsPath
        if ($cache -and $cache.Items) {
            $script:FlashCentsMode = $false
            Fill-FlashGrid @($cache.Items)
            return
        }
    }
    if (-not (Get-Token)) { Set-Status 'Geen API-sleutel ingesteld.' 'fout'; return }
    if ($script:FlashLoading) { return }
    $script:FlashLoading = $true
    $btnFLoad.Enabled = $false
    try {
        $items = New-Object System.Collections.ArrayList
        $cursor = $null; $n = 0
        do {
            $q = '/products?limit=50'
            if ($cursor) { $q += '&cursor=' + [uri]::EscapeDataString($cursor) }
            $page = Invoke-Whatnot $q
            foreach ($prod in @($page.data)) {
                $n++
                Set-Status "Producten ophalen... ($n)" 'grijs'; [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 120
                $vr = Invoke-Whatnot "/products/$($prod.id)/variants?limit=50"
                $vars = @($vr.data)
                foreach ($v in $vars) {
                    if (-not $v.price -or -not $v.price.amount) { continue }
                    $title = [string]$prod.title
                    if ($vars.Count -gt 1 -and $v.selected_options) {
                        $opt = (@($v.selected_options) | ForEach-Object { $_.value }) -join ' / '
                        if ($opt) { $title += " ($opt)" }
                    }
                    $qty = ''
                    if ($v.inventory -and $null -ne $v.inventory.available_quantity) { $qty = [string]$v.inventory.available_quantity }
                    [void]$items.Add([pscustomobject]@{ ProductId = [string]$prod.id; VariantId = [string]$v.id; Title = $title; Amount = [string]$v.price.amount; Currency = [string]$v.price.currency; Qty = $qty })
                }
            }
            $cursor = $page.next_cursor
        } while ($cursor)
        $script:FlashCentsMode = Detect-CentsMode @($items | ForEach-Object { $_.Amount })
        $sorted = @($items | Sort-Object Title)
        Save-JsonFile $FlashProductsPath ([pscustomobject]@{ Loaded = (Get-Date).ToString('o'); CentsMode = $script:FlashCentsMode; Items = $sorted })
        Write-Log ("Flashsales: {0} producten geladen (centen-modus: {1})" -f $sorted.Count, $script:FlashCentsMode)
        Fill-FlashGrid $sorted
        Set-Status ("{0} producten geladen voor flashsales." -f $sorted.Count) 'ok'
    } catch {
        $code = Get-HttpCode $_
        Write-Log "Producten laden mislukt: $_"
        if ($code -eq 401 -or $code -eq 403) {
            [System.Windows.Forms.MessageBox]::Show("Je API-sleutel mag de producten niet lezen (code $code).`n`nMaak in Whatnot een nieuwe sleutel met ook de rechten voor voorraad lezen EN voorraad schrijven (read:inventory en write:inventory), en plak die via 'Instellingen > API-sleutel wijzigen'.", 'Rechten ontbreken') | Out-Null
        } else {
            [System.Windows.Forms.MessageBox]::Show("Producten ophalen mislukt: $($_.Exception.Message)", 'Flashsales') | Out-Null
        }
        Set-Status 'Producten ophalen mislukt.' 'fout'
    } finally {
        $script:FlashLoading = $false
        $btnFLoad.Enabled = $true
    }
}

function Apply-FlashFilter {
    $q = $txtFZoek.Text.Trim().ToLower()
    try { $grid.EndEdit() | Out-Null; $grid.CurrentCell = $null } catch {}
    foreach ($r in $grid.Rows) {
        $sel = [bool]$r.Cells['Sel'].Value
        $r.Visible = ($sel -or -not $q -or ([string]$r.Cells['Product'].Value).ToLower().Contains($q))
    }
}

# ---------- Korting berekenen en kleuren ----------
function Update-FlashRow($r) {
    $p = $r.Tag
    $normal = Amount-ToDec $p.Amount
    $f = Parse-UserPrice $r.Cells['Flash'].Value
    $cK = $r.Cells['Korting']; $cF = $r.Cells['Flash']
    $cK.Style.ForeColor = $ThDim; $cK.Style.Font = $null
    $cF.Style.ForeColor = $ThGreenText
    if ($null -eq $f) {
        $cK.Value = ''
        if ([string]$cF.Value) { $cK.Value = 'ongeldig'; $cK.Style.ForeColor = $ThRed }
        return
    }
    $cF.Value = Fmt-Eur $f
    if ($normal -le 0) { $cK.Value = '?'; return }
    $pct = [Math]::Round((1 - ($f / $normal)) * 100)
    if ($f -ge $normal) {
        $cK.Value = 'niet lager'; $cK.Style.ForeColor = $ThRed
        $cF.Style.ForeColor = $ThRed
    } elseif ($pct -gt $FlashMaxDiscount) {
        $cK.Value = "! -$pct%"; $cK.Style.ForeColor = $ThRed
        $cK.Style.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
        $cF.Style.ForeColor = $ThRed
    } else {
        $cK.Value = "-$pct%"
    }
    if (-not [bool]$r.Cells['Sel'].Value) { $r.Cells['Sel'].Value = $true }
}
$grid.add_CellEndEdit({ param($s, $e) if ($grid.Columns[$e.ColumnIndex].Name -eq 'Flash') { Update-FlashRow $grid.Rows[$e.RowIndex]; Update-FlashPanel } })
$grid.add_CurrentCellDirtyStateChanged({ if ($grid.IsCurrentCellDirty -and $grid.CurrentCell -is [System.Windows.Forms.DataGridViewCheckBoxCell]) { $grid.CommitEdit('CurrentCellChange') | Out-Null } })
$grid.add_CellValueChanged({ param($s, $e) if ($e.RowIndex -ge 0 -and $grid.Columns[$e.ColumnIndex].Name -eq 'Sel') { Update-FlashPanel } })
$txtFZoek.add_TextChanged({ Apply-FlashFilter })

function Get-SelectedFlashRows {
    return @($grid.Rows | Where-Object { [bool]$_.Cells['Sel'].Value })
}

# ---------- Per set aanvinken ----------
$DefaultFlashSets = 'Ascended Heroes, 30th Celebration, Delta Reign, Phantasmal Flames, Mega Evolution, Destined Rivals, Journey Together, Prismatic Evolutions, Surging Sparks, Black Bolt, White Flare'
function Get-FlashSetNames {
    $raw = [string]$script:Config.FlashSets
    if (-not $raw.Trim()) { $raw = $DefaultFlashSets }
    return @($raw -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}
function Get-SetRows($name) {
    $n = ([string]$name).ToLower()
    return @($grid.Rows | Where-Object { ([string]$_.Tag.Title).ToLower().Contains($n) })
}
function Refresh-SetCombo {
    $cmbFSet.Items.Clear()
    [void]$cmbFSet.Items.Add('(kies een set)')
    foreach ($nm in (Get-FlashSetNames)) {
        $cnt = @(Get-SetRows $nm).Count
        if ($cnt -gt 0) { [void]$cmbFSet.Items.Add(("{0}  ({1})" -f $nm, $cnt)) }
    }
    $cmbFSet.SelectedIndex = 0
}
$btnFSet.add_Click({
    if ($cmbFSet.SelectedIndex -le 0) { [System.Windows.Forms.MessageBox]::Show('Kies eerst een set in de lijst.', 'Set') | Out-Null; return }
    $name = ([string]$cmbFSet.SelectedItem) -replace '\s+\(\d+\)$', ''
    $grid.EndEdit() | Out-Null
    $rows = @(Get-SetRows $name)
    foreach ($r in $rows) { $r.Cells['Sel'].Value = $true }
    $txtFZoek.Text = $name
    Apply-FlashFilter; Update-FlashPanel
    Set-Status ("{0}: {1} product(en) aangevinkt. Vul nu per product de flashprijs in." -f $name, $rows.Count) 'ok'
})
$btnFSetEdit.add_Click({
    $cur = (Get-FlashSetNames) -join ', '
    $t = [Microsoft.VisualBasic.Interaction]::InputBox("Setnamen, gescheiden door komma's.`nEen product hoort bij een set als de setnaam in de producttitel staat.", 'Sets bewerken', $cur)
    if (-not $t.Trim()) { return }
    $script:Config.FlashSets = $t.Trim(); Save-Config
    Refresh-SetCombo
})

# ---------- Presets en laatste flashsale ----------
function Get-CurrentFlashSetup {
    $items = @()
    foreach ($r in (Get-SelectedFlashRows)) {
        $f = Parse-UserPrice $r.Cells['Flash'].Value
        $items += [pscustomobject]@{ ProductId = $r.Tag.ProductId; VariantId = $r.Tag.VariantId; Title = $r.Tag.Title; Flash = $(if ($null -ne $f) { $f.ToString('0.00', $Inv) } else { '' }) }
    }
    return [pscustomobject]@{ Minutes = $script:FlashMinutesSel; Items = $items }
}
function Apply-FlashSetup($setup) {
    if (-not $setup) { return }
    $grid.EndEdit() | Out-Null
    $missing = @()
    foreach ($r in $grid.Rows) { $r.Cells['Sel'].Value = $false; $r.Cells['Flash'].Value = ''; $r.Cells['Korting'].Value = '' }
    foreach ($it in @($setup.Items)) {
        $row = $null
        foreach ($r in $grid.Rows) { if ($r.Tag.VariantId -eq [string]$it.VariantId) { $row = $r; break } }
        if (-not $row) { $missing += [string]$it.Title; continue }
        $row.Cells['Sel'].Value = $true
        if ($it.Flash) { $row.Cells['Flash'].Value = Fmt-Eur ([decimal]::Parse([string]$it.Flash, $Inv)); Update-FlashRow $row }
    }
    $m = [int]$setup.Minutes
    foreach ($rb in $script:DurButtons) { if ([int]$rb.Tag -eq $m) { $rb.Checked = $true } }
    Apply-FlashFilter
    Update-FlashPanel
    if ($missing.Count -gt 0) {
        [System.Windows.Forms.MessageBox]::Show("Deze producten staan niet (meer) in de lijst. Klik eventueel op 'Producten verversen':`n`n" + ($missing -join "`n"), 'Flashsales') | Out-Null
    }
}
function Get-FlashPresets {
    $p = Load-JsonFile $FlashPresetsPath
    if (-not $p) { return @() }
    return @($p)
}
function Refresh-PresetCombo {
    $cmbFPreset.Items.Clear()
    [void]$cmbFPreset.Items.Add('(kies een preset)')
    foreach ($p in (Get-FlashPresets)) { [void]$cmbFPreset.Items.Add([string]$p.Name) }
    $cmbFPreset.SelectedIndex = 0
}
$cmbFPreset.add_SelectionChangeCommitted({
    if ($cmbFPreset.SelectedIndex -le 0) { return }
    $name = [string]$cmbFPreset.SelectedItem
    $p = Get-FlashPresets | Where-Object { $_.Name -eq $name } | Select-Object -First 1
    Apply-FlashSetup $p
})
$btnFSavePreset.add_Click({
    $grid.EndEdit() | Out-Null
    $setup = Get-CurrentFlashSetup
    if (@($setup.Items).Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Vink eerst producten aan en vul de flashprijzen in.', 'Preset') | Out-Null; return }
    $name = [Microsoft.VisualBasic.Interaction]::InputBox('Naam voor deze preset:', 'Preset opslaan', '').Trim()
    if (-not $name) { return }
    $list = @(Get-FlashPresets | Where-Object { $_.Name -ne $name })
    $list += [pscustomobject]@{ Name = $name; Minutes = $setup.Minutes; Items = $setup.Items }
    Save-JsonFile $FlashPresetsPath $list
    Refresh-PresetCombo
    $cmbFPreset.SelectedItem = $name
})
$btnFDelPreset.add_Click({
    if ($cmbFPreset.SelectedIndex -le 0) { [System.Windows.Forms.MessageBox]::Show('Kies eerst een preset in de lijst.', 'Preset') | Out-Null; return }
    $name = [string]$cmbFPreset.SelectedItem
    if ([System.Windows.Forms.MessageBox]::Show("Preset '$name' verwijderen?", 'Preset', 'YesNo') -ne 'Yes') { return }
    Save-JsonFile $FlashPresetsPath @(Get-FlashPresets | Where-Object { $_.Name -ne $name })
    Refresh-PresetCombo
})
$btnFClear.add_Click({
    $grid.EndEdit() | Out-Null
    foreach ($r in $grid.Rows) { $r.Cells['Sel'].Value = $false; $r.Cells['Flash'].Value = ''; $r.Cells['Korting'].Value = '' }
    Apply-FlashFilter; Update-FlashPanel
})
$btnFRepeat.add_Click({ Apply-FlashSetup (Load-JsonFile $FlashLastPath) })
$btnFLoad.add_Click({ Load-FlashProducts $true })

# ---------- Paneel bijwerken ----------
function Update-FlashPanel {
    if ($script:FlashActive) {
        $left = ([DateTime]::Parse($script:FlashActive.EndUtc, $Inv, [System.Globalization.DateTimeStyles]::RoundtripKind)) - [DateTime]::UtcNow
        if ($left.TotalSeconds -lt 0) { $left = [TimeSpan]::Zero }
        $lblFClock.Text = ('{0:00}:{1:00}' -f [Math]::Floor($left.TotalMinutes), $left.Seconds)
        $lblFClock.ForeColor = [System.Drawing.Color]::FromArgb(244, 180, 0)
        $cnt = @($script:FlashActive.Items).Count
        if ($left.TotalSeconds -le 0) { $lblFInfo.Text = 'PRIJZEN WORDEN TERUGGEZET...' } else { $lblFInfo.Text = "FLASHSALE LOOPT - $cnt product(en)" }
        if (-not $script:FlashUiLocked) {
            $grid.EndEdit() | Out-Null
            $grid.ReadOnly = $true; $btnFStart.Enabled = $false; $btnFRepeat.Enabled = $false; $flowDur.Enabled = $false
            $cmbFPreset.Enabled = $false; $btnFClear.Enabled = $false; $btnFLoad.Enabled = $false
            $btnFSavePreset.Enabled = $false; $btnFDelPreset.Enabled = $false; $txtFZoek.Enabled = $false; $cmbFSet.Enabled = $false; $btnFSet.Enabled = $false; $btnFSetEdit.Enabled = $false
            $script:FlashUiLocked = $true
        }
        $tabFlash.Text = "Flashsales (" + $lblFClock.Text + ")"
    } else {
        $sel = @(Get-SelectedFlashRows).Count
        $lblFClock.Text = ('{0:00}:00' -f $script:FlashMinutesSel)
        $lblFClock.ForeColor = [System.Drawing.Color]::White
        $lblFInfo.Text = "KLAAR OM TE STARTEN - $sel geselecteerd"
        if ($script:FlashUiLocked -or $null -eq $script:FlashUiLocked) {
            $grid.ReadOnly = $false
            foreach ($cn in @('Product', 'Normaal', 'Korting', 'Voorraad')) { $grid.Columns[$cn].ReadOnly = $true }
            $btnFStart.Enabled = $true; $flowDur.Enabled = $true; $cmbFPreset.Enabled = $true; $btnFClear.Enabled = $true
            $btnFSavePreset.Enabled = $true; $btnFDelPreset.Enabled = $true; $txtFZoek.Enabled = $true; $cmbFSet.Enabled = $true; $btnFSet.Enabled = $true; $btnFSetEdit.Enabled = $true
            if (-not $script:FlashLoading) { $btnFLoad.Enabled = $true }
            $script:FlashUiLocked = $false
        }
        $last = Load-JsonFile $FlashLastPath
        if ($last -and @($last.Items).Count -gt 0) {
            $when = ''
            try { $when = ' - ' + ([DateTime]::Parse([string]$last.Started, $Inv, [System.Globalization.DateTimeStyles]::RoundtripKind)).ToLocalTime().ToString('dd-MM HH:mm') } catch {}
            $btnFRepeat.Text = "Laatste flashsale opnieuw`n" + ("{0} product(en) - {1} min{2}" -f @($last.Items).Count, $last.Minutes, $when)
            $btnFRepeat.Enabled = $true
        } else {
            $btnFRepeat.Text = "Laatste flashsale opnieuw`n(nog geen)"
            $btnFRepeat.Enabled = $false
        }
        $tabFlash.Text = 'Flashsales'
    }
}

# ---------- Prijzen naar Whatnot sturen ----------
function Send-Prices($entries, [string]$field) {
    # $entries: items met ProductId, VariantId, Currency en het veld met het bedrag.
    # Geeft de VariantIds terug die gelukt zijn.
    $ok = New-Object System.Collections.Generic.HashSet[string]
    foreach ($grp in ($entries | Group-Object ProductId)) {
        $chunk = @($grp.Group)
        for ($i = 0; $i -lt $chunk.Count; $i += 10) {
            $part = @($chunk[$i..([Math]::Min($i + 9, $chunk.Count - 1))])
            $vars = @()
            foreach ($e in $part) {
                $price = @{ amount = [string]$e.$field }
                if ($e.Currency) { $price.currency = [string]$e.Currency }
                $vars += @{ id = [string]$e.VariantId; price = $price }
            }
            try {
                Start-Sleep -Milliseconds 120
                $res = Invoke-WhatnotSend 'PATCH' "/products/$($grp.Name)/variants" @{ variants = $vars; allow_partial_updates = $true }
                $bad = New-Object System.Collections.Generic.HashSet[string]
                if ($res -and $res.errors) { foreach ($er in @($res.errors)) { [void]$bad.Add([string]$er.id); Write-Log ("Prijs variant {0}: {1} {2}" -f $er.id, $er.code, $er.message) } }
                foreach ($e in $part) { if (-not $bad.Contains([string]$e.VariantId)) { [void]$ok.Add([string]$e.VariantId) } }
            } catch {
                Write-Log ("Prijs aanpassen product {0} mislukt: {1}" -f $grp.Name, $_)
            }
        }
    }
    return ,$ok
}

function Write-FlashBanner {
    if (-not $script:FlashActive) { Write-Banner ''; return }
    $left = ([DateTime]::Parse($script:FlashActive.EndUtc, $Inv, [System.Globalization.DateTimeStyles]::RoundtripKind)) - [DateTime]::UtcNow
    if ($left.TotalSeconds -le 0) { Write-Banner ''; return }
    $first = @($script:FlashActive.Items)[0]
    $txt = "FLASH: " + $first.Title + " nu " + (Fmt-Eur ([decimal]::Parse([string]$first.FlashDec, $Inv)))
    $more = @($script:FlashActive.Items).Count - 1
    if ($more -gt 0) { $txt += " (+$more)" }
    $txt += ('  -  nog {0:00}:{1:00}' -f [Math]::Floor($left.TotalMinutes), $left.Seconds)
    Write-Banner $txt
}

function Start-Flash {
    $grid.EndEdit() | Out-Null
    $rows = @(Get-SelectedFlashRows)
    if ($rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Vink eerst een of meer producten aan.', 'Flashsale') | Out-Null; return }
    foreach ($r in $rows) {
        if ($null -eq (Parse-UserPrice $r.Cells['Flash'].Value)) {
            [System.Windows.Forms.MessageBox]::Show("Vul een geldige flashprijs in voor:`n$($r.Tag.Title)", 'Flashsale') | Out-Null; return
        }
    }
    Set-Status 'Actuele prijzen controleren bij Whatnot...' 'grijs'; [System.Windows.Forms.Application]::DoEvents()
    # Actuele normale prijs ophalen, zodat we precies die terugzetten
    $items = @()
    $fresh = @{}
    try {
        foreach ($prodId in @($rows | ForEach-Object { $_.Tag.ProductId } | Select-Object -Unique)) {
            Start-Sleep -Milliseconds 120
            foreach ($v in @((Invoke-Whatnot "/products/$prodId/variants?limit=50").data)) { $fresh[[string]$v.id] = $v }
        }
    } catch {
        Set-Status 'Flashsale niet gestart.' 'fout'
        [System.Windows.Forms.MessageBox]::Show("Kon de actuele prijzen niet ophalen. Er is niets veranderd.`n`n$($_.Exception.Message)", 'Flashsale') | Out-Null
        return
    }
    $warn = @()
    foreach ($r in $rows) {
        $p = $r.Tag
        $v = $fresh[[string]$p.VariantId]
        if (-not $v -or -not $v.price) { [System.Windows.Forms.MessageBox]::Show("Product niet meer gevonden op Whatnot:`n$($p.Title)`n`nKlik op 'Producten verversen'. Er is niets veranderd.", 'Flashsale') | Out-Null; Set-Status 'Flashsale niet gestart.' 'fout'; return }
        $orig = [string]$v.price.amount
        $normal = Amount-ToDec $orig
        $f = Parse-UserPrice $r.Cells['Flash'].Value
        if ($f -ge $normal) { [System.Windows.Forms.MessageBox]::Show("De flashprijs moet lager zijn dan de normale prijs ($(Fmt-Eur $normal)):`n$($p.Title)", 'Flashsale') | Out-Null; Set-Status 'Flashsale niet gestart.' 'fout'; return }
        $pct = [Math]::Round((1 - ($f / $normal)) * 100)
        if ($pct -gt $FlashMaxDiscount) { $warn += ("{0}:  {1} -> {2}  (-{3}%)" -f $p.Title, (Fmt-Eur $normal), (Fmt-Eur $f), $pct) }
        $items += [pscustomobject]@{ ProductId = $p.ProductId; VariantId = $p.VariantId; Title = $p.Title; Currency = [string]$v.price.currency; OrigAmount = $orig; FlashAmount = (Dec-ToAmount $f); FlashDec = $f.ToString('0.00', $Inv); Restored = $false }
    }
    if ($warn.Count -gt 0) {
        $msg = "Meer dan $FlashMaxDiscount% korting:`n`n" + ($warn -join "`n") + "`n`nWeet je dit zeker?`nNa het starten kun je de flashsale niet meer stoppen."
        $ans = [System.Windows.Forms.MessageBox]::Show($msg, 'Weet je dit zeker?', 'YesNo', 'Warning', 'Button2')
        if ($ans -ne 'Yes') { Set-Status 'Flashsale niet gestart. Pas de prijs aan.' 'grijs'; return }
    }
    $mins = [int]$script:FlashMinutesSel
    $active = [pscustomobject]@{ Started = [DateTime]::UtcNow.ToString('o'); EndUtc = [DateTime]::UtcNow.AddMinutes($mins).ToString('o'); Minutes = $mins; Items = $items }
    # Eerst opslaan, zodat de oude prijzen ook na een crash teruggezet worden
    Save-JsonFile $FlashActivePath $active
    Set-Status 'Flashprijzen naar Whatnot sturen...' 'grijs'; [System.Windows.Forms.Application]::DoEvents()
    $ok = Send-Prices $items 'FlashAmount'
    if ($ok.Count -lt $items.Count) {
        # Niet alles gelukt: alles terugdraaien
        $failed = @($items | Where-Object { -not $ok.Contains([string]$_.VariantId) } | ForEach-Object { $_.Title })
        foreach ($it in $items) { if (-not $ok.Contains([string]$it.VariantId)) { $it.Restored = $true } }
        $script:FlashActive = $active
        $active.EndUtc = [DateTime]::UtcNow.ToString('o')
        Save-JsonFile $FlashActivePath $active
        Restore-Flash
        [System.Windows.Forms.MessageBox]::Show("Flashsale niet gestart: bij deze producten lukte het niet om de prijs aan te passen:`n`n" + ($failed -join "`n") + "`n`nAlle prijzen worden teruggezet. Kijk in het logbestand voor details. Heeft je API-sleutel het recht 'write:inventory'?", 'Flashsale') | Out-Null
        return
    }
    # Laatste flashsale onthouden (voor de knop 'opnieuw')
    $last = [pscustomobject]@{ Started = $active.Started; Minutes = $mins; Items = @($items | ForEach-Object { [pscustomobject]@{ ProductId = $_.ProductId; VariantId = $_.VariantId; Title = $_.Title; Flash = $_.FlashDec } }) }
    Save-JsonFile $FlashLastPath $last
    $script:FlashActive = $active
    Write-Log ("Flashsale gestart: {0} product(en), {1} min" -f $items.Count, $mins)
    Set-Status ("Flashsale loopt: {0} product(en), {1} minuten." -f $items.Count, $mins) 'ok'
    Update-FlashPanel; Write-FlashBanner
}

function Restore-Flash {
    if (-not $script:FlashActive) { return }
    $todo = @($script:FlashActive.Items | Where-Object { -not $_.Restored })
    if ($todo.Count -gt 0) {
        Set-Status 'Flashsale afgelopen: normale prijzen terugzetten...' 'grijs'; [System.Windows.Forms.Application]::DoEvents()
        $ok = Send-Prices $todo 'OrigAmount'
        foreach ($it in $todo) { if ($ok.Contains([string]$it.VariantId)) { $it.Restored = $true } }
        Save-JsonFile $FlashActivePath $script:FlashActive
    }
    $left = @($script:FlashActive.Items | Where-Object { -not $_.Restored })
    if ($left.Count -gt 0) {
        $script:FlashNextRetry = [DateTime]::UtcNow.AddSeconds(30)
        Set-Status ("Let op: {0} prijs/prijzen nog niet teruggezet. Nieuwe poging over 30 sec." -f $left.Count) 'fout'
        Write-Log ("Terugzetten nog niet gelukt voor: " + (($left | ForEach-Object { $_.Title }) -join ', '))
        return
    }
    Remove-Item $FlashActivePath -Force -ErrorAction SilentlyContinue
    Write-Log 'Flashsale afgelopen, alle prijzen teruggezet'
    $script:FlashActive = $null
    Write-Banner ''
    Set-Status 'Flashsale afgelopen. Alle normale prijzen staan weer terug.' 'ok'
    Update-FlashPanel
}

$btnFStart.add_Click({ if (-not $script:FlashActive) { Start-Flash } })

$flashTimer = New-Object System.Windows.Forms.Timer
$flashTimer.Interval = 1000
$flashTimer.add_Tick({
    if (-not $script:FlashActive) { return }
    try {
        $end = [DateTime]::Parse($script:FlashActive.EndUtc, $Inv, [System.Globalization.DateTimeStyles]::RoundtripKind)
        Update-FlashPanel
        Write-FlashBanner
        if ([DateTime]::UtcNow -ge $end -and [DateTime]::UtcNow -ge $script:FlashNextRetry) {
            $script:FlashNextRetry = [DateTime]::UtcNow.AddSeconds(30)
            Restore-Flash
        }
    } catch { Write-Log "Flash-timer: $_" }
})

function Init-Flash {
    Refresh-PresetCombo
    foreach ($rb in $script:DurButtons) { if ([int]$rb.Tag -eq 15) { $rb.Checked = $true } }
    Load-FlashProducts $false
    # Liep er nog een flashsale toen het programma afsloot? Dan oppakken of meteen terugzetten.
    $act = Load-JsonFile $FlashActivePath
    if ($act -and @($act.Items).Count -gt 0) {
        $script:FlashActive = $act
        Write-Log 'Lopende flashsale gevonden bij opstarten'
    }
    Update-FlashPanel
    Write-FlashBanner
    $flashTimer.Start()
}

# ---------- Wachtrij voor de streamers ----------
$QueuePath = Join-Path $DataDir 'wachtrij.json'
$script:Queue = New-Object System.Collections.ArrayList
$script:QIndex = -1
try {
    $cutQ = (Get-Date).AddHours(-24).ToString('o')
    $loaded = @(Read-JsonList $QueuePath | Where-Object { -not ($_.Status -eq 'klaar' -and [string]$_.Time -lt $cutQ) } | Sort-Object -Property @{ Expression = { [string]$_.Time } })
    foreach ($q in $loaded) {
        if (-not $q.Buyer) { continue }
        [void]$script:Queue.Add([pscustomobject]@{
            Buyer = [string]$q.Buyer; ShowId = [string]$q.ShowId
            Items = @($q.Items | ForEach-Object { [string]$_ }); Orders = @($q.Orders | ForEach-Object { [string]$_ })
            Time = [string]$q.Time; Status = [string]$q.Status; Label = [bool]$q.Label; Printed = [bool]$q.Printed })
    }
    for ($i = 0; $i -lt $script:Queue.Count; $i++) { if ($script:Queue[$i].Status -eq 'bezig') { $script:QIndex = $i } }
    if ($script:QIndex -lt 0) { for ($i = $script:Queue.Count - 1; $i -ge 0; $i--) { if ($script:Queue[$i].Status -eq 'klaar') { $script:QIndex = $i; break } } }
} catch { Write-Log "Wachtrij inlezen mislukt: $_" }

function Save-Queue {
    try { ConvertTo-Json -InputObject @($script:Queue) -Depth 4 | Set-Content $QueuePath -Encoding UTF8 } catch { Write-Log "Wachtrij opslaan mislukt: $_" }
}

function Add-ToQueue($o, $data) {
    try {
        $items = @($data.Titles)
        if ($items.Count -eq 0) { $items = @([string]$data.Product) }
        $buyer = [string]$data.Buyer
        $show = [string]$o.show_id
        $needLabel = ($script:Config.PrintMode -eq 'queue') -and -not $data.NoLabel
        [void]$script:Queue.Add([pscustomobject]@{
            Buyer = $buyer; ShowId = $show; Items = $items; Orders = @([string]$o.id)
            Time = (Get-Date).ToString('o'); Status = 'wacht'; Label = [bool]$needLabel; Printed = $false })
        # Nog niemand aan de beurt? Dan begint deze koper meteen.
        # Nog niemand aan de beurt? Dan begint deze koper meteen (en komt zijn label er meteen uit).
        # Wie daarna koopt, wacht in de rij: dat label komt bij 'Volgende'.
        if (-not (Get-QueueCurrent)) { Move-Queue 1 $true; return }
        Save-Queue; Refresh-Queue
    } catch { Write-Log "Toevoegen aan wachtrij mislukt: $_" }
}

function Move-Queue([int]$dir, [bool]$auto = $false) {
    if ($dir -gt 0) {
        if ($script:QIndex -ge 0 -and $script:QIndex -lt $script:Queue.Count) {
            if ($auto -and $script:Queue[$script:QIndex].Status -eq 'bezig') { Refresh-Queue; return }
            if ($script:Queue[$script:QIndex].Status -eq 'bezig') { $script:Queue[$script:QIndex].Status = 'klaar' }
        }
        $startI = 0
        if (Get-QueueCurrent) { $startI = [Math]::Max(0, $script:QIndex + 1) }
        for ($i = $startI; $i -lt $script:Queue.Count; $i++) {
            if ($script:Queue[$i].Status -eq 'wacht') { $script:QIndex = $i; $script:Queue[$i].Status = 'bezig'; Print-QueueEntry $script:Queue[$i] $false; break }
        }
    } else {
        # Terug naar de vorige koper (werkt ook als de wachtrij leeg is of na een herstart/update)
        $curI = -1
        for ($i = 0; $i -lt $script:Queue.Count; $i++) { if ($script:Queue[$i].Status -eq 'bezig') { $curI = $i; break } }
        $from = $(if ($curI -ge 0) { $curI - 1 } else { $script:Queue.Count - 1 })
        $prev = -1
        for ($i = $from; $i -ge 0; $i--) { if ($script:Queue[$i].Status -eq 'klaar') { $prev = $i; break } }
        if ($prev -ge 0) {
            if ($curI -ge 0) { $script:Queue[$curI].Status = 'wacht' }
            $script:QIndex = $prev; $script:Queue[$prev].Status = 'bezig'
        } else {
            Set-Status 'Er is geen vorige koper om terug te halen.' 'info'
        }
    }
    Save-Queue; Refresh-Queue
}

function Print-QueueEntry($q, [bool]$force) {
    # In de stand 'Label printen bij Volgende': de sticker van deze koper printen
    if (-not $q) { return }
    if (-not $force -and (-not $q.Label -or $q.Printed)) { return }
    $d = [pscustomobject]@{ OrderId = [string](@($q.Orders)[0]); Buyer = [string]$q.Buyer; Product = (@($q.Items) -join ', '); Price = ''; Time = (Get-Date) }
    try {
        Print-Label $d
        $q.Printed = $true
        Write-Log ("Sticker geprint via wachtrij: order {0} ({1})" -f $d.OrderId, $d.Buyer)
        Add-Row $d 'Geprint (wachtrij)'
    } catch {
        Write-Log "Printen via wachtrij mislukt: $_"
        Add-Row $d 'FOUT'
        Set-Status "Printen mislukt: $($_.Exception.Message)" 'fout'
    }
}

function Get-QueueCurrent {
    if ($script:QIndex -ge 0 -and $script:QIndex -lt $script:Queue.Count -and $script:Queue[$script:QIndex].Status -eq 'bezig') { return $script:Queue[$script:QIndex] }
    return $null
}
function Get-QueueWaiting { return @($script:Queue | Where-Object { $_.Status -eq 'wacht' }) }

$OverlayHtml = @'
<!DOCTYPE html>
<html lang="nl">
<head>
<meta charset="utf-8">
<title>Wachtrij - The TCG Plug</title>
<style>
  html, body { margin:0; padding:0; background:transparent; overflow:hidden; }
  /* Ontworpen voor een bron van 420 x 560; schaalt mee met de breedte */
  .panel { position:absolute; left:0; top:0; width:100vw; font-size:calc(100vw / 42);
    font-family:'Segoe UI', Arial, sans-serif; color:#f3ece0; box-sizing:border-box;
    background:linear-gradient(180deg, rgba(14,11,16,.92), rgba(22,16,13,.92));
    border:.25em solid #c4922f; border-radius:1.6em; padding:1.4em 1.4em 1.2em;
    box-shadow:0 0 1.6em rgba(232,190,92,.25), inset 0 0 0 .1em rgba(250,215,130,.15); }
  .top { display:flex; align-items:center; gap:1em; }
  .top img { width:4.6em; height:4.6em; filter:drop-shadow(0 0 .6em rgba(232,190,92,.5)); }
  .title { font-size:2.3em; font-weight:900; letter-spacing:.12em; line-height:1;
    background:linear-gradient(180deg,#fff0b4,#ecc362 45%,#c4922f 62%,#fcdc8c); -webkit-background-clip:text; background-clip:text; color:transparent; }
  .count { margin-left:auto; font-size:1.4em; font-weight:800; color:#1a1108; background:#e8be5c;
    border-radius:1em; padding:.2em .8em; white-space:nowrap; }
  .lbl { margin:1.3em 0 .5em; font-size:1.2em; font-weight:900; letter-spacing:.24em; color:#ffd98a; }
  .now { border:.2em solid #e8be5c; border-radius:1.1em; padding:.9em 1.1em;
    background:linear-gradient(180deg, rgba(232,190,92,.20), rgba(232,190,92,.06));
    box-shadow:0 0 1.2em rgba(232,190,92,.35); transition:transform .35s ease; }
  .now.pop { animation:pop .7s ease; }
  @keyframes pop { 0% { transform:scale(.94); box-shadow:0 0 0 rgba(232,190,92,0);} 45% { transform:scale(1.03); box-shadow:0 0 2.4em rgba(232,190,92,.8);} 100% { transform:scale(1);} }
  .now .name { font-size:2.5em; font-weight:900; color:#fff; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; text-shadow:0 .1em .3em #000; }
  .now .items { margin-top:.35em; font-size:1.45em; font-weight:700; color:#ffe6ad; line-height:1.35;
    display:-webkit-box; -webkit-line-clamp:2; -webkit-box-orient:vertical; overflow:hidden; }
  .now.empty .name { font-size:1.6em; font-weight:700; color:#bfb3a0; }
  ol { list-style:none; margin:0; padding:0; }
  li { display:flex; align-items:center; gap:.9em; padding:.55em .2em; border-bottom:.1em solid rgba(196,146,48,.25); }
  li:last-child { border-bottom:0; }
  .nr { flex:none; width:2em; height:2em; border-radius:50%; display:flex; align-items:center; justify-content:center;
    font-weight:900; font-size:1.2em; color:#1a1108; background:linear-gradient(180deg,#f5d58c,#c4922f); }
  .who { min-width:0; flex:1; }
  .who .n { font-size:1.55em; font-weight:800; color:#fff; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .who .p { font-size:1.15em; font-weight:600; color:#d8c9ad; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .more { margin-top:.5em; text-align:center; font-size:1.25em; font-weight:800; color:#e8be5c; }
  .none { font-size:1.3em; color:#a99d8a; padding:.4em .2em; }
</style>
</head>
<body>
<div class="panel" id="panel">
  <div class="top">
    <img src="data:image/png;base64,__LOGO__" alt="">
    <div class="title">WACHTRIJ</div>
    <div class="count" id="count">0</div>
  </div>
  <div class="lbl">NU AAN DE BEURT</div>
  <div class="now empty" id="now"><div class="name">Wachten op de volgende koper...</div></div>
  <div class="lbl">DAARNA</div>
  <ol id="next"></ol>
  <div class="more" id="more"></div>
</div>
<script>
// Hoeveel kopers onder "DAARNA" (pas aan als je wilt)
var AANTAL_DAARNA = 5;
var lastKey = null;
function esc(t) { return String(t == null ? '' : t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function render(d) {
  if (!d) return;
  var wait = d.next || [];
  document.getElementById('count').textContent = wait.length + (d.now ? 1 : 0);
  var now = document.getElementById('now');
  if (d.now) {
    now.className = 'now';
    now.innerHTML = '<div class="name">' + esc(d.now.buyer) + '</div><div class="items">' + esc((d.now.items || []).join(' • ')) + '</div>';
    var key = d.now.buyer + '|' + d.now.since;
    if (lastKey !== null && key !== lastKey) { now.classList.remove('pop'); void now.offsetWidth; now.classList.add('pop'); }
    lastKey = key;
  } else {
    now.className = 'now empty';
    now.innerHTML = '<div class="name">Wachten op de volgende koper...</div>';
    lastKey = '';
  }
  var ol = document.getElementById('next'), html = '';
  for (var i = 0; i < Math.min(AANTAL_DAARNA, wait.length); i++) {
    html += '<li><div class="nr">' + (i + 1) + '</div><div class="who"><div class="n">' + esc(wait[i].buyer) + '</div><div class="p">' + esc((wait[i].items || []).join(' • ')) + '</div></div></li>';
  }
  ol.innerHTML = html || '<li class="none">Nog niemand in de wachtrij</li>';
  document.getElementById('more').textContent = wait.length > AANTAL_DAARNA ? ('+ nog ' + (wait.length - AANTAL_DAARNA) + ' in de wachtrij') : '';
}
// De tool schrijft wachtrij_data.js in dezelfde map; die lezen we elke seconde opnieuw in.
function poll() {
  var old = document.getElementById('dataScript');
  if (old) old.parentNode.removeChild(old);
  var s = document.createElement('script');
  s.id = 'dataScript';
  s.src = 'wachtrij_data.js?t=' + Date.now();
  s.onload = function () { try { render(window.WACHTRIJ); } catch (e) {} };
  document.body.appendChild(s);
}
poll();
setInterval(poll, 1000);
</script>
</body>
</html>

'@
function Ensure-Overlay {
    try {
        $dir = Join-Path $PSScriptRoot 'OBS'
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
        $html = $OverlayHtml.Replace('__LOGO__', [string]$script:LogoB64)
        [System.IO.File]::WriteAllText((Join-Path $dir 'wachtrij_overlay.html'), $html, (New-Object System.Text.UTF8Encoding($false)))
    } catch { Write-Log "Wachtrij-overlay schrijven mislukt: $_" }
}

function Write-ObsFiles($cur, $wait) {
    # Tekstbestanden voor OBS (Tekstbron > "Lezen uit bestand")
    try {
        $dir = Join-Path $PSScriptRoot 'OBS'
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
        $nu = ''; $items = ''
        if ($cur) { $nu = $cur.Buyer; $items = (@($cur.Items) -join "`r`n") }
        $next = (@($wait | Select-Object -First 5 | ForEach-Object { $_.Buyer }) -join "`r`n")
        [System.IO.File]::WriteAllText((Join-Path $dir 'nu_aan_de_beurt.txt'), $nu, [Text.Encoding]::UTF8)
        [System.IO.File]::WriteAllText((Join-Path $dir 'nu_gekocht.txt'), $items, [Text.Encoding]::UTF8)
        [System.IO.File]::WriteAllText((Join-Path $dir 'hierna.txt'), $next, [Text.Encoding]::UTF8)
        # Gegevens voor de wachtrij in beeld (wachtrij_overlay.html)
        $nowObj = $null
        if ($cur) { $nowObj = [ordered]@{ buyer = [string]$cur.Buyer; items = @($cur.Items | ForEach-Object { [string]$_ }); since = [string]$cur.Time } }
        $nextArr = @($wait | Select-Object -First 30 | ForEach-Object { [ordered]@{ buyer = [string]$_.Buyer; items = @($_.Items | ForEach-Object { [string]$_ }) } })
        # laatste nieuwe aankoop (voor het effect in de banner)
        $lastObj = $null
        if ($script:Queue.Count -gt 0) { $l = $script:Queue[$script:Queue.Count - 1]; $lastObj = [ordered]@{ buyer = [string]$l.Buyer; items = @($l.Items | ForEach-Object { [string]$_ }); time = [string]$l.Time + '|' + [string](@($l.Orders)[0]) } }
        $obj = [ordered]@{ now = $nowObj; next = $nextArr; total = ($wait | Measure-Object).Count; last = $lastObj; winner = $script:Winner; volgers = $(if ([int]$script:Config.FollowGoal -gt 0) { [ordered]@{ aantal = [int]$script:Config.FollowCount; doel = [int]$script:Config.FollowGoal; platform = [string]$script:Config.FollowPlatform } } else { $null }); updated = (Get-Date).ToString('HH:mm:ss'); gaUit = [bool]$script:Config.GiveawayHidden }
        $js = 'window.WACHTRIJ = ' + (ConvertTo-Json -InputObject $obj -Depth 5 -Compress) + ';'
        [System.IO.File]::WriteAllText((Join-Path $dir 'wachtrij_data.js'), $js, (New-Object System.Text.UTF8Encoding($false)))
        # Ook naast de banner, zodat de wachtrij in de horizontale banner komt
        $bdir = Join-Path $PSScriptRoot 'Banners'
        if (-not (Test-Path $bdir)) { New-Item -ItemType Directory -Path $bdir | Out-Null }
        [System.IO.File]::WriteAllText((Join-Path $bdir 'wachtrij_data.js'), $js, (New-Object System.Text.UTF8Encoding($false)))
    } catch { Write-Log "OBS-bestanden schrijven mislukt: $_" }
}

# --- tabblad ---
$tabQueue = New-Object System.Windows.Forms.TabPage; $tabQueue.Text = 'Wachtrij'
[void]$tabs.TabPages.Add($tabQueue)

# ---- Kaart 'NU AAN DE BEURT' met grote knoppen ----
$fQHdr  = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$fQName = New-Object System.Drawing.Font('Segoe UI', 19, [System.Drawing.FontStyle]::Bold)
$fQItem = New-Object System.Drawing.Font('Segoe UI', 10.5)
$pnlQWrap = New-Object System.Windows.Forms.Panel; $pnlQWrap.Dock = 'Top'; $pnlQWrap.Padding = New-Object System.Windows.Forms.Padding(10, 10, 10, 6)
$pnlQWrap.BackColor = $ThBg
$pnlQCard = New-Object System.Windows.Forms.Panel; $pnlQCard.Dock = 'Fill'; $pnlQCard.BackColor = [System.Drawing.Color]::FromArgb(30, 23, 16)
$pnlQCard.Padding = New-Object System.Windows.Forms.Padding(16, 10, 12, 10)
$pnlQCard.add_Paint({ param($s, $e)
    $pen = New-Object System.Drawing.Pen($ThGold, 2); $e.Graphics.DrawRectangle($pen, 1, 1, $s.Width - 3, $s.Height - 3); $pen.Dispose()
    $br = New-Object System.Drawing.SolidBrush($ThGold); $e.Graphics.FillRectangle($br, 1, 1, 6, $s.Height - 3); $br.Dispose()
})
$pnlQCard.add_Resize({ $this.Invalidate() })
$flQBtns = New-Object System.Windows.Forms.FlowLayoutPanel; $flQBtns.Dock = 'Right'; $flQBtns.AutoSize = $true; $flQBtns.WrapContents = $false; $flQBtns.AutoSizeMode = 'GrowAndShrink'
$flQBtns.BackColor = [System.Drawing.Color]::FromArgb(30, 23, 16)
$btnQPrev = New-Object System.Windows.Forms.Button; $btnQPrev.Text = [char]0x25C0 + '  Vorige'; $btnQPrev.AutoSize = $true
$btnQPrev.Font = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
$btnQNext = New-Object System.Windows.Forms.Button; $btnQNext.Text = 'VOLGENDE  ' + [char]0x25B6; $btnQNext.AutoSize = $true
$btnQNext.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
$btnQNext.BackColor = $ThGold; $btnQNext.ForeColor = [System.Drawing.Color]::FromArgb(24, 16, 8)
$hQBtn = [int]([Math]::Max(58, $fQName.Height * 1.75))
$btnQPrev.MinimumSize = New-Object System.Drawing.Size(([int]($hQBtn * 1.9)), $hQBtn)
$btnQNext.MinimumSize = New-Object System.Drawing.Size(([int]($hQBtn * 3.3)), $hQBtn)
$btnQPrev.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0); $btnQNext.Margin = New-Object System.Windows.Forms.Padding(0)
$flQBtns.Controls.AddRange(@($btnQPrev, $btnQNext))
$lblQHdr = New-Object System.Windows.Forms.Label; $lblQHdr.Dock = 'Top'; $lblQHdr.AutoSize = $false; $lblQHdr.Height = $fQHdr.Height + 4
$lblQHdr.Font = $fQHdr; $lblQHdr.ForeColor = $ThGold; $lblQHdr.Text = 'NU AAN DE BEURT'
$lblQName = New-Object System.Windows.Forms.Label; $lblQName.Dock = 'Top'; $lblQName.AutoSize = $false; $lblQName.Height = $fQName.Height + 4; $lblQName.AutoEllipsis = $true
$lblQName.Font = $fQName; $lblQName.ForeColor = [System.Drawing.Color]::White
$lblQItems = New-Object System.Windows.Forms.Label; $lblQItems.Dock = 'Fill'; $lblQItems.AutoEllipsis = $true
$lblQItems.Font = $fQItem; $lblQItems.ForeColor = [System.Drawing.Color]::FromArgb(255, 226, 160)
$pnlQText = New-Object System.Windows.Forms.Panel; $pnlQText.Dock = 'Fill'; $pnlQText.BackColor = [System.Drawing.Color]::FromArgb(30, 23, 16)
$pnlQText.Controls.Add($lblQItems); $pnlQText.Controls.Add($lblQName); $pnlQText.Controls.Add($lblQHdr)
$pnlQCard.Controls.Add($pnlQText); $pnlQCard.Controls.Add($flQBtns)
$pnlQWrap.Controls.Add($pnlQCard)
$hCard = [int]([Math]::Max($hQBtn, ($lblQHdr.Height + $lblQName.Height + 2 * $fQItem.Height + 4)) + 20)
$pnlQWrap.Height = $hCard + 16
$flQBtns.Padding = New-Object System.Windows.Forms.Padding(0, ([int][Math]::Max(0, ($hCard - 20 - $hQBtn) / 2)), 0, 0)
# compat: oude naam
$lblQNow = $lblQName

# ---- Kopje 'DAARNA' ----
$lblQNextHdr = New-Object System.Windows.Forms.Label; $lblQNextHdr.Dock = 'Top'; $lblQNextHdr.AutoSize = $false
$lblQNextHdr.Height = $fQHdr.Height + 12; $lblQNextHdr.Font = $fQHdr; $lblQNextHdr.ForeColor = $ThGold
$lblQNextHdr.Padding = New-Object System.Windows.Forms.Padding(12, 4, 0, 0); $lblQNextHdr.Text = 'DAARNA'

# ---- Lijst ----
$pnlQList = New-Object System.Windows.Forms.Panel; $pnlQList.Dock = 'Fill'; $pnlQList.Padding = New-Object System.Windows.Forms.Padding(10, 0, 10, 4); $pnlQList.BackColor = $ThBg
$listQ = New-Object System.Windows.Forms.ListView
$listQ.View = 'Details'; $listQ.FullRowSelect = $true; $listQ.GridLines = $false; $listQ.Dock = 'Fill'; $listQ.HeaderStyle = 'Nonclickable'
$listQ.Font = New-Object System.Drawing.Font('Segoe UI', 11)
$imgQ = New-Object System.Windows.Forms.ImageList; $imgQ.ImageSize = New-Object System.Drawing.Size(1, ([int]($listQ.Font.Height * 1.7))); $listQ.SmallImageList = $imgQ
[void]$listQ.Columns.Add('Nr', 50); [void]$listQ.Columns.Add('Koper', 220); [void]$listQ.Columns.Add('Gekocht', 400); [void]$listQ.Columns.Add('Sinds', 80)
function Fit-QueueColumns {
    try {
        $w = $listQ.ClientSize.Width - $listQ.Columns[0].Width - $listQ.Columns[1].Width - $listQ.Columns[3].Width - 2
        if ($w -gt 120) { $listQ.Columns[2].Width = $w }
    } catch {}
}
$listQ.add_Resize({ Fit-QueueColumns })
$pnlQList.Controls.Add($listQ)

# ---- Onderbalk: opties en extra knoppen ----
$flQOpt = New-Object System.Windows.Forms.FlowLayoutPanel; $flQOpt.Dock = 'Bottom'; $flQOpt.AutoSize = $true; $flQOpt.WrapContents = $true; $flQOpt.AutoSizeMode = 'GrowAndShrink'
$flQOpt.Padding = New-Object System.Windows.Forms.Padding(10, 8, 10, 8); $flQOpt.BackColor = $ThPanel
$flQOpt.add_Paint({ param($s, $e) $pen = New-Object System.Drawing.Pen($ThLine); $e.Graphics.DrawLine($pen, 0, 0, $s.Width, 0); $pen.Dispose() })
function New-QSmallBtn([string]$t) {
    $b = New-Object System.Windows.Forms.Button; $b.Text = $t; $b.AutoSize = $true
    $b.Padding = New-Object System.Windows.Forms.Padding(8, 2, 8, 2); $b.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
    return $b
}
$btnQBig = New-QSmallBtn 'Groot scherm openen'
$btnQLabel = New-QSmallBtn 'Label nu-klant opnieuw'
$btnQClear = New-QSmallBtn 'Wachtrij leegmaken'
$btnQOverlay = New-QSmallBtn 'Map met overlay'
$chkQPrint = New-Object System.Windows.Forms.CheckBox; $chkQPrint.Text = "Label pas printen bij 'Volgende'"; $chkQPrint.AutoSize = $true
$chkQPrint.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$chkQPrint.Checked = ($script:Config.PrintMode -eq 'queue')
$chkQKeys = New-Object System.Windows.Forms.CheckBox; $chkQKeys.Text = 'Clicker werkt altijd (Page Up / Page Down)'; $chkQKeys.AutoSize = $true
$chkQKeys.Checked = [bool]$script:Config.QueueHotkeys
$chkQPrint.Margin = New-Object System.Windows.Forms.Padding(16, 6, 12, 0); $chkQKeys.Margin = New-Object System.Windows.Forms.Padding(0, 6, 0, 0)
$btnQWin = New-QSmallBtn ([string][char]0x2605 + ' Giveaway-winnaar')
$btnQWin.BackColor = [System.Drawing.Color]::FromArgb(110, 50, 190); $btnQWin.ForeColor = [System.Drawing.Color]::White
$btnQWin.add_Click({
    $name = [Microsoft.VisualBasic.Interaction]::InputBox("Gebruikersnaam van de winnaar (bijv. @sanne.tcg):", 'Giveaway-winnaar in de banner', '')
    if (-not $name.Trim()) { return }
    $prize = [Microsoft.VisualBasic.Interaction]::InputBox("Wat heeft de winnaar gewonnen?", 'Giveaway-winnaar in de banner', [string]$script:Config.GiveawayPrize)
    if (-not $prize.Trim()) { $prize = [string]$script:Config.GiveawayPrize }
    Set-Winner $name.Trim() $prize.Trim()
    Set-Status ("Winnaar-effect gestart voor " + $name.Trim()) 'ok'
})
$chkSingle = New-Object System.Windows.Forms.CheckBox; $chkSingle.Text = 'SINGLE SHOW: 1 label per koper, geen wachtrij/effecten'; $chkSingle.AutoSize = $true
$chkSingle.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold); $chkSingle.ForeColor = [System.Drawing.Color]::FromArgb(143, 211, 255)
$chkSingle.Margin = New-Object System.Windows.Forms.Padding(16, 6, 0, 0); $chkSingle.Checked = [bool]$script:Config.SingleMode
function Set-SingleMode([bool]$on) {
    $script:Config.SingleMode = $on; Save-Config
    if ($chkSingle.Checked -ne $on) { $chkSingle.Checked = $on }
    $form.Text = $(if ($on) { "Whatnot Stickerprinter v$AppVersion   -   SINGLE SHOW-MODUS" } else { "Whatnot Stickerprinter v$AppVersion" })
    Write-Log ("Single show-modus: " + $(if ($on) { 'AAN' } else { 'UIT' }))
}
$chkSingle.add_CheckedChanged({ if ([bool]$script:Config.SingleMode -ne $chkSingle.Checked) { Set-SingleMode $chkSingle.Checked; Set-Status $(if ($chkSingle.Checked) { 'Single show-modus AAN: 1 label per koper, geen wachtrij of effecten.' } else { 'Single show-modus UIT: alles weer zoals normaal.' }) 'ok' } })
function Set-GiveawayHidden([bool]$on) {
    $script:Config.GiveawayHidden = $on; Save-Config
    try { if ($chkGaUit.Checked -ne $on) { $chkGaUit.Checked = $on } } catch {}
    try { Refresh-Queue } catch {}
    Write-Log ("Giveaway in de banner: " + $(if ($on) { 'UIT (verborgen)' } else { 'weer AAN' }))
}
$chkGaUit = New-Object System.Windows.Forms.CheckBox; $chkGaUit.Text = 'Giveaway uit banner'; $chkGaUit.AutoSize = $true
$chkGaUit.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold); $chkGaUit.ForeColor = [System.Drawing.Color]::FromArgb(255, 196, 120)
$chkGaUit.Margin = New-Object System.Windows.Forms.Padding(16, 6, 0, 0); $chkGaUit.Checked = [bool]$script:Config.GiveawayHidden
$chkGaUit.add_CheckedChanged({ if ([bool]$script:Config.GiveawayHidden -ne $chkGaUit.Checked) { Set-GiveawayHidden $chkGaUit.Checked; Set-Status $(if ($chkGaUit.Checked) { 'Giveaway-slide is uit de banner gehaald.' } else { 'Giveaway-slide staat weer in de banner.' }) 'ok' } })
$chkSkipBrk = New-Object System.Windows.Forms.CheckBox; $chkSkipBrk.Text = 'Geen labels voor breaks'; $chkSkipBrk.AutoSize = $true
$chkSkipBrk.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold); $chkSkipBrk.ForeColor = [System.Drawing.Color]::FromArgb(255, 196, 120)
$chkSkipBrk.Margin = New-Object System.Windows.Forms.Padding(16, 6, 0, 0); $chkSkipBrk.Checked = [bool]$script:Config.SkipBreaks
$chkSkipBrk.add_CheckedChanged({ $script:Config.SkipBreaks = $chkSkipBrk.Checked; Save-Config; Set-Status $(if ($chkSkipBrk.Checked) { "Breaks: geen labels voor aankopen met 'break' in de titel." } else { 'Breaks: er komen weer labels voor break-aankopen.' }) 'ok' })
$flQOpt.Controls.AddRange(@($btnQWin, $btnQBig, $btnQLabel, $btnQClear, $chkQPrint, $chkQKeys, $chkSingle, $chkSkipBrk, $chkGaUit))
$tipQ = New-Object System.Windows.Forms.ToolTip
$tipQ.SetToolTip($chkGaUit, 'Aan: de buyers-giveaway verdwijnt uit de banner (bijv. als de giveaway is gedaan). Gaat vanzelf weer uit als je een nieuwe banner ophaalt.')
$tipQ.SetToolTip($chkSkipBrk, 'Aan: aankopen met het woord break in de titel krijgen geen label en komen niet in de wachtrij (die haal je na de break uit de overlay). Giveaways (behalve giftcards) en gewone shop-aankopen worden wel geprint.')
$tipQ.SetToolTip($chkSingle, 'Aan: bij de eerste aankoop van een koper in deze show komt meteen een label; volgende aankopen van die koper niet. Niets in de wachtrij en geen aankoop-effecten in de banner. Uit: alles weer zoals normaal.')
$tipQ.SetToolTip($chkQPrint, 'Aan: de sticker komt pas uit de printer als die koper aan de beurt is (Volgende of clicker). Uit: meteen bij elke verkoop.')
$chkQPrint.add_CheckedChanged({
    $script:Config.PrintMode = $(if ($chkQPrint.Checked) { 'queue' } else { 'sale' }); Save-Config
    if ($chkQPrint.Checked) { [System.Windows.Forms.MessageBox]::Show("Vanaf nu komt het label pas uit de printer als je op 'Volgende' drukt (of de clicker gebruikt).`n`nVerkopen die al in de wachtrij staan, krijgen geen label bij 'Volgende'. Gebruik daarvoor 'Label nu-klant opnieuw'.", 'Labels') | Out-Null }
})
$btnQLabel.add_Click({ $c = Get-QueueCurrent; if ($c) { Print-QueueEntry $c $true; Save-Queue } else { [System.Windows.Forms.MessageBox]::Show('Er is nu niemand aan de beurt.', 'Label') | Out-Null } })
$btnQOverlay.add_Click({ Ensure-Overlay; Start-Process explorer.exe ('"' + (Join-Path $PSScriptRoot 'OBS') + '"') })

$tabQueue.Controls.Add($pnlQList); $tabQueue.Controls.Add($lblQNextHdr); $tabQueue.Controls.Add($pnlQWrap); $tabQueue.Controls.Add($flQOpt)

# --- groot scherm ---
$script:BigForm = $null
$script:ColorLogo = $null
try {
    $script:LogoB64 = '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'
    $lb = [Convert]::FromBase64String($script:LogoB64)
    $lms = New-Object System.IO.MemoryStream(,$lb)
    $script:ColorLogo = New-Object System.Drawing.Bitmap([System.Drawing.Image]::FromStream($lms))
} catch { Write-Log "Logo voor groot scherm laden mislukt: $_" }
$rndB = New-Object System.Random(7)
$script:BigStars = @(for ($i = 0; $i -lt 140; $i++) { ,@($rndB.NextDouble(), $rndB.NextDouble(), (0.6 + $rndB.NextDouble() * 1.6), (40 + $rndB.Next(0, 160))) })

function New-RoundPath([single]$x, [single]$y, [single]$w, [single]$h, [single]$r) {
    $p = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = [single]([Math]::Min($r * 2, [Math]::Min($w, $h)))
    $p.AddArc($x, $y, $d, $d, 180, 90); $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90); $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $p.CloseFigure(); return $p
}
function Get-BigFitFont($g, [string]$text, [single]$maxW, [single]$start, [single]$min, $style) {
    $sz = $start
    while ($true) {
        $f = New-Object System.Drawing.Font('Segoe UI', $sz, $style, [System.Drawing.GraphicsUnit]::Pixel)
        if ($g.MeasureString($text, $f).Width -le $maxW -or $sz -le $min) { return $f }
        $f.Dispose(); $sz = [single]($sz * 0.92)
    }
}
function Get-GoldBrush([System.Drawing.RectangleF]$r) {
    $rr = New-Object System.Drawing.RectangleF($r.X, $r.Y, [Math]::Max(1, $r.Width), [Math]::Max(1, $r.Height))
    $br = New-Object System.Drawing.Drawing2D.LinearGradientBrush($rr, [System.Drawing.Color]::White, [System.Drawing.Color]::White, [single]90)
    $cb = New-Object System.Drawing.Drawing2D.ColorBlend(4)
    $cb.Colors = @([System.Drawing.Color]::FromArgb(255, 240, 180), [System.Drawing.Color]::FromArgb(236, 195, 98), [System.Drawing.Color]::FromArgb(196, 146, 48), [System.Drawing.Color]::FromArgb(252, 220, 140))
    $cb.Positions = @([single]0, [single]0.45, [single]0.62, [single]1)
    $br.InterpolationColors = $cb
    return $br
}
function Draw-GoldText($g, [string]$text, $font, [single]$cx, [single]$y) {
    $sz = $g.MeasureString($text, $font)
    $x = [single]($cx - $sz.Width / 2)
    $sh = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(150, 0, 0, 0))
    $g.DrawString($text, $font, $sh, [single]($x + 3), [single]($y + 4)); $sh.Dispose()
    $br = Get-GoldBrush (New-Object System.Drawing.RectangleF($x, $y, $sz.Width, $sz.Height))
    $g.DrawString($text, $font, $br, $x, $y); $br.Dispose()
    return $sz.Height
}
function Draw-Diamond($g, [single]$cx, [single]$cy, [single]$r, $color) {
    $pts = [System.Drawing.PointF[]]@((New-Object System.Drawing.PointF($cx, ($cy - $r))), (New-Object System.Drawing.PointF(($cx + $r), $cy)), (New-Object System.Drawing.PointF($cx, ($cy + $r))), (New-Object System.Drawing.PointF(($cx - $r), $cy)))
    $b = New-Object System.Drawing.SolidBrush($color); $g.FillPolygon($b, $pts); $b.Dispose()
}

function Draw-Big($g, $size) {
    $W = [single]$size.Width; $H = [single]$size.Height
    if ($W -lt 50 -or $H -lt 50) { return }
    $s = [single]([Math]::Min($W / 1100, $H / 720))
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'; $g.InterpolationMode = 'HighQualityBicubic'
    $gold = [System.Drawing.Color]::FromArgb(232, 190, 92); $goldDim = [System.Drawing.Color]::FromArgb(196, 146, 48)

    # achtergrond + sterren
    $bg = New-Object System.Drawing.Drawing2D.LinearGradientBrush((New-Object System.Drawing.RectangleF(0, 0, $W, $H)), [System.Drawing.Color]::FromArgb(9, 7, 12), [System.Drawing.Color]::FromArgb(24, 17, 12), [single]90)
    $g.FillRectangle($bg, 0, 0, $W, $H); $bg.Dispose()
    foreach ($st in $script:BigStars) {
        $sb = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb([int]$st[3], 255, 230, 170))
        $r = [single]($st[2] * $s); $g.FillEllipse($sb, [single]($st[0] * $W - $r), [single]($st[1] * $H - $r), [single]($r * 2), [single]($r * 2)); $sb.Dispose()
    }
    # gouden kader
    $m = [single](18 * $s)
    $pf = New-RoundPath $m $m ($W - 2 * $m) ($H - 2 * $m) (26 * $s)
    $pen = New-Object System.Drawing.Pen($goldDim, [single](3 * $s)); $g.DrawPath($pen, $pf); $pen.Dispose(); $pf.Dispose()

    # kop met logo
    $logoS = [single](96 * $s)
    if ($script:ColorLogo) { $g.DrawImage($script:ColorLogo, [single]($m + 22 * $s), [single]($m + 16 * $s), $logoS, $logoS) }
    $fH = New-Object System.Drawing.Font('Segoe UI', [single](26 * $s), [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
    $tw = $g.MeasureString('NU AAN DE BEURT', $fH).Width
    $hy = [single]($m + 40 * $s)
    [void](Draw-GoldText $g 'NU AAN DE BEURT' $fH ($W / 2) $hy)
    $ly = [single]($hy + 18 * $s)
    $lp = New-Object System.Drawing.Pen($goldDim, [single](2 * $s))
    $g.DrawLine($lp, [single]($W / 2 - $tw / 2 - 150 * $s), $ly, [single]($W / 2 - $tw / 2 - 20 * $s), $ly)
    $g.DrawLine($lp, [single]($W / 2 + $tw / 2 + 20 * $s), $ly, [single]($W / 2 + $tw / 2 + 150 * $s), $ly); $lp.Dispose()
    $fH.Dispose()

    $cur = Get-QueueCurrent; $wait = Get-QueueWaiting

    # kaart met huidige koper
    $cx = [single]($m + 40 * $s); $cy = [single]($m + 130 * $s); $cw = [single]($W - 2 * $cx)
    $nextH = [single](120 * $s); $footH = [single](34 * $s)
    $ch = [single]($H - $cy - $nextH - $footH - $m - 24 * $s)
    $pc = New-RoundPath $cx $cy $cw $ch (22 * $s)
    $cardBr = New-Object System.Drawing.Drawing2D.LinearGradientBrush((New-Object System.Drawing.RectangleF($cx, $cy, $cw, $ch)), [System.Drawing.Color]::FromArgb(235, 26, 20, 16), [System.Drawing.Color]::FromArgb(235, 12, 10, 12), [single]90)
    $g.FillPath($cardBr, $pc); $cardBr.Dispose()
    $glow = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(60, 232, 190, 92), [single](10 * $s)); $g.DrawPath($glow, $pc); $glow.Dispose()
    $cp = New-Object System.Drawing.Pen($gold, [single](2.5 * $s)); $g.DrawPath($cp, $pc); $cp.Dispose(); $pc.Dispose()

    if ($cur) {
        $fN = Get-BigFitFont $g ([string]$cur.Buyer) ($cw - 80 * $s) (84 * $s) (28 * $s) ([System.Drawing.FontStyle]::Bold)
        $nh = $g.MeasureString([string]$cur.Buyer, $fN).Height
        # producten: lettergrootte zo kiezen dat alles past
        $lines = @($cur.Items)
        $avail = [single]($ch - 36 * $s - $nh - 30 * $s)
        $fsz = [single](34 * $s)
        $maxLines = [Math]::Max(1, [Math]::Floor($avail / ($fsz * 1.45)))
        while ($lines.Count -gt $maxLines -and $fsz -gt 18 * $s) { $fsz = [single]($fsz * 0.9); $maxLines = [Math]::Max(1, [Math]::Floor($avail / ($fsz * 1.45))) }
        if ($lines.Count -gt $maxLines) { $extra = $lines.Count - ($maxLines - 1); $lines = @($lines[0..($maxLines - 2)]) + @("+ nog $extra meer") }
        # alles verticaal in het midden van de kaart
        $total = [single]($nh + 30 * $s + $lines.Count * $fsz * 1.45)
        $top = [single]([Math]::Max($cy + 18 * $s, $cy + ($ch - $total) / 2))
        $nh = Draw-GoldText $g ([string]$cur.Buyer) $fN ($W / 2) $top; $fN.Dispose()
        $sy = [single]($top + $nh + 6 * $s)
        $sp = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(120, 196, 146, 48), [single](1.5 * $s))
        $g.DrawLine($sp, [single]($W / 2 - 220 * $s), $sy, [single]($W / 2 - 16 * $s), $sy); $g.DrawLine($sp, [single]($W / 2 + 16 * $s), $sy, [single]($W / 2 + 220 * $s), $sy); $sp.Dispose()
        Draw-Diamond $g ($W / 2) $sy (7 * $s) $gold
        $fI = New-Object System.Drawing.Font('Segoe UI', $fsz, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Pixel)
        $white = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(245, 240, 230))
        $iy = [single]($sy + 16 * $s)
        foreach ($ln in $lines) {
            $txt = [string]$ln
            while ($g.MeasureString($txt, $fI).Width -gt ($cw - 120 * $s) -and $txt.Length -gt 4) { $txt = $txt.Substring(0, $txt.Length - 2) }
            if ($txt -ne [string]$ln) { $txt = $txt.TrimEnd() + '...' }
            $w2 = $g.MeasureString($txt, $fI).Width
            $tx = [single]($W / 2 - $w2 / 2 + 14 * $s)
            Draw-Diamond $g ([single]($tx - 16 * $s)) ([single]($iy + $fsz * 0.62)) (5 * $s) $goldDim
            $g.DrawString($txt, $fI, $white, $tx, $iy)
            $iy = [single]($iy + $fsz * 1.45)
        }
        $fI.Dispose(); $white.Dispose()
    } else {
        $fE = New-Object System.Drawing.Font('Segoe UI', [single](30 * $s), [System.Drawing.FontStyle]::Italic, [System.Drawing.GraphicsUnit]::Pixel)
        $gb = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(150, 150, 150))
        $t = 'Wachten op de volgende verkoop...'; $tsz = $g.MeasureString($t, $fE)
        $g.DrawString($t, $fE, $gb, [single]($W / 2 - $tsz.Width / 2), [single]($cy + $ch / 2 - $tsz.Height / 2)); $fE.Dispose(); $gb.Dispose()
    }

    # daarna: genummerde kaartjes
    $ny = [single]($cy + $ch + 20 * $s)
    $fL = New-Object System.Drawing.Font('Segoe UI', [single](18 * $s), [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
    $glb = New-Object System.Drawing.SolidBrush($goldDim)
    $g.DrawString('DAARNA', $fL, $glb, $cx, $ny); $glb.Dispose()
    $py = [single]($ny + 30 * $s); $ph = [single]($nextH - 36 * $s)
    $show = @($wait | Select-Object -First 4)
    if ($show.Count -eq 0) {
        $gb = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(130, 130, 130))
        $fE = New-Object System.Drawing.Font('Segoe UI', [single](20 * $s), [System.Drawing.FontStyle]::Italic, [System.Drawing.GraphicsUnit]::Pixel)
        $g.DrawString('Nog niemand in de wachtrij', $fE, $gb, $cx, [single]($py + 12 * $s)); $fE.Dispose(); $gb.Dispose()
    } else {
        $more = $wait.Count - $show.Count
        $slots = $show.Count + $(if ($more -gt 0) { 1 } else { 0 })
        $gap = [single](14 * $s)
        $pw = [single](($cw - $gap * ($slots - 1)) / [Math]::Max(4, $slots))
        $px = $cx; $n = 1
        foreach ($q in $show) {
            $pp = New-RoundPath $px $py $pw $ph (14 * $s)
            $pb = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(230, 22, 18, 16)); $g.FillPath($pb, $pp); $pb.Dispose()
            $ppen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(170, 196, 146, 48), [single](1.5 * $s)); $g.DrawPath($ppen, $pp); $ppen.Dispose(); $pp.Dispose()
            $cr = [single](17 * $s); $ccx = [single]($px + 14 * $s + $cr); $ccy = [single]($py + $ph / 2)
            $gbr = Get-GoldBrush (New-Object System.Drawing.RectangleF(($ccx - $cr), ($ccy - $cr), ($cr * 2), ($cr * 2)))
            $g.FillEllipse($gbr, [single]($ccx - $cr), [single]($ccy - $cr), [single]($cr * 2), [single]($cr * 2)); $gbr.Dispose()
            $fNum = New-Object System.Drawing.Font('Segoe UI', [single](17 * $s), [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
            $nb = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(20, 14, 8))
            $ns = $g.MeasureString([string]$n, $fNum); $g.DrawString([string]$n, $fNum, $nb, [single]($ccx - $ns.Width / 2), [single]($ccy - $ns.Height / 2)); $fNum.Dispose(); $nb.Dispose()
            $tx = [single]($ccx + $cr + 10 * $s); $tw2 = [single]($px + $pw - $tx - 10 * $s)
            $fQ = Get-BigFitFont $g ([string]$q.Buyer) $tw2 (22 * $s) (12 * $s) ([System.Drawing.FontStyle]::Bold)
            $wb = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(240, 235, 225))
            $g.DrawString([string]$q.Buyer, $fQ, $wb, $tx, [single]($ccy - $fQ.Size * 0.95)); $fQ.Dispose(); $wb.Dispose()
            $cnt = @($q.Items).Count
            $fS = New-Object System.Drawing.Font('Segoe UI', [single](14 * $s), [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Pixel)
            $gb2 = New-Object System.Drawing.SolidBrush($goldDim)
            $sub = if ($cnt -eq 1) { '1 product' } else { "$cnt producten" }
            $g.DrawString($sub, $fS, $gb2, $tx, [single]($ccy + 2 * $s)); $fS.Dispose(); $gb2.Dispose()
            $px = [single]($px + $pw + $gap); $n++
        }
        if ($more -gt 0) {
            $pp = New-RoundPath $px $py ([single]($pw * 0.6)) $ph (14 * $s)
            $pb = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(200, 22, 18, 16)); $g.FillPath($pb, $pp); $pb.Dispose(); $pp.Dispose()
            $fM = New-Object System.Drawing.Font('Segoe UI', [single](24 * $s), [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
            $mb = New-Object System.Drawing.SolidBrush($goldDim); $ms = $g.MeasureString("+$more", $fM)
            $g.DrawString("+$more", $fM, $mb, [single]($px + $pw * 0.3 - $ms.Width / 2), [single]($py + $ph / 2 - $ms.Height / 2)); $fM.Dispose(); $mb.Dispose()
        }
    }
    $fL.Dispose()
    # voetregel
    $fF = New-Object System.Drawing.Font('Segoe UI', [single](12 * $s), [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Pixel)
    $fb = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(105, 100, 95))
    $tip = 'Volgende: Page Down / pijl rechts / spatie      Vorige: Page Up / pijl links      Flashsale-paneel: F9      Volledig scherm: F11'
    $ts = $g.MeasureString($tip, $fF); $g.DrawString($tip, $fF, $fb, [single]($W / 2 - $ts.Width / 2), [single]($H - $m - 26 * $s)); $fF.Dispose(); $fb.Dispose()
}

# --- flashsale-paneel op het grote scherm ---
function New-DarkButton([string]$text, [int]$x, [int]$y, [int]$w, [int]$h) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text; $b.Location = New-Object System.Drawing.Point($x, $y); $b.Size = New-Object System.Drawing.Size($w, $h)
    $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(196, 146, 48)
    $b.BackColor = [System.Drawing.Color]::FromArgb(30, 24, 20); $b.ForeColor = [System.Drawing.Color]::FromArgb(240, 230, 210)
    $b.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
    $b.TabStop = $false; $b.Cursor = 'Hand'
    return $b
}

function New-BigFlashPanel {
    $P = @{}
    $gold = [System.Drawing.Color]::FromArgb(232, 190, 92)
    $fp = New-Object System.Windows.Forms.Panel
    $fp.Dock = 'Right'; $fp.Width = 330; $fp.BackColor = [System.Drawing.Color]::FromArgb(16, 13, 12)
    $P.Panel = $fp

    $t = New-Object System.Windows.Forms.Label; $t.Text = [char]0x26A1 + ' FLASHSALE'; $t.Location = New-Object System.Drawing.Point(16, 14); $t.AutoSize = $true
    $t.ForeColor = $gold; $t.Font = New-Object System.Drawing.Font('Segoe UI', 16, [System.Drawing.FontStyle]::Bold)
    $clock = New-Object System.Windows.Forms.Label; $clock.Location = New-Object System.Drawing.Point(10, 50); $clock.Size = New-Object System.Drawing.Size(310, 70)
    $clock.TextAlign = 'MiddleCenter'; $clock.ForeColor = [System.Drawing.Color]::White; $clock.Font = New-Object System.Drawing.Font('Segoe UI', 38, [System.Drawing.FontStyle]::Bold)
    $info = New-Object System.Windows.Forms.Label; $info.Location = New-Object System.Drawing.Point(10, 120); $info.Size = New-Object System.Drawing.Size(310, 22)
    $info.TextAlign = 'MiddleCenter'; $info.ForeColor = [System.Drawing.Color]::FromArgb(244, 180, 0); $info.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $P.Clock = $clock; $P.Info = $info
    $bUp = New-DarkButton ([char]0x2B06 + ' Update') 200 14 112 28
    $bUp.BackColor = [System.Drawing.Color]::FromArgb(232, 190, 92); $bUp.ForeColor = [System.Drawing.Color]::FromArgb(20, 14, 8); $bUp.Visible = $false
    $bUp.add_Click({ if ($script:UpdateAvailable) { Do-Update $script:UpdateAvailable } })
    $P.Upd = $bUp

    $lp = New-Object System.Windows.Forms.Label; $lp.Text = 'Preset'; $lp.Location = New-Object System.Drawing.Point(16, 154); $lp.AutoSize = $true
    $lp.ForeColor = [System.Drawing.Color]::FromArgb(196, 146, 48); $lp.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $cmb = New-Object System.Windows.Forms.ComboBox; $cmb.DropDownStyle = 'DropDownList'; $cmb.Location = New-Object System.Drawing.Point(16, 174); $cmb.Size = New-Object System.Drawing.Size(296, 28)
    $cmb.FlatStyle = 'Flat'; $cmb.BackColor = [System.Drawing.Color]::FromArgb(30, 24, 20); $cmb.ForeColor = [System.Drawing.Color]::White
    $cmb.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $cmb.add_SelectionChangeCommitted({
        param($s, $e)
        if ($s.SelectedIndex -le 0) { return }
        $name = [string]$s.SelectedItem
        $p = Get-FlashPresets | Where-Object { $_.Name -eq $name } | Select-Object -First 1
        if ($p) { Apply-FlashSetup $p; try { $cmbFPreset.SelectedItem = $name } catch {} }
        Update-BigFlash $true
    })
    $P.Preset = $cmb

    $ld = New-Object System.Windows.Forms.Label; $ld.Text = 'Duur (minuten)'; $ld.Location = New-Object System.Drawing.Point(16, 212); $ld.AutoSize = $true
    $ld.ForeColor = [System.Drawing.Color]::FromArgb(196, 146, 48); $ld.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $durs = @(); $i = 0
    foreach ($mm in $FlashMinutes) {
        $b = New-DarkButton ([string]$mm) (16 + ($i % 4) * 75) (232 + [Math]::Floor($i / 4) * 38) 70 32
        $b.Tag = $mm
        $b.add_Click({ param($s, $e) foreach ($rb in $script:DurButtons) { if ([int]$rb.Tag -eq [int]$s.Tag) { $rb.Checked = $true } }; Update-BigFlash $true })
        $durs += $b; $i++
    }
    $P.Durs = $durs

    $ls = New-Object System.Windows.Forms.Label; $ls.Text = 'Producten'; $ls.Location = New-Object System.Drawing.Point(16, 314); $ls.AutoSize = $true
    $ls.ForeColor = [System.Drawing.Color]::FromArgb(196, 146, 48); $ls.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $lst = New-Object System.Windows.Forms.ListBox; $lst.Location = New-Object System.Drawing.Point(16, 334); $lst.Size = New-Object System.Drawing.Size(296, 120)
    $lst.Anchor = 'Top,Left,Right,Bottom'; $lst.BorderStyle = 'None'; $lst.IntegralHeight = $false
    $lst.BackColor = [System.Drawing.Color]::FromArgb(24, 19, 16); $lst.ForeColor = [System.Drawing.Color]::FromArgb(240, 235, 225)
    $lst.Font = New-Object System.Drawing.Font('Segoe UI', 10); $lst.TabStop = $false; $lst.SelectionMode = 'None'
    $P.List = $lst

    $bPick = New-DarkButton 'Producten kiezen / prijzen aanpassen' 16 0 296 34
    $bPick.Anchor = 'Left,Right,Bottom'
    $bPick.add_Click({ try { if ($form.WindowState -eq 'Minimized') { $form.WindowState = 'Normal' }; $tabs.SelectedTab = $tabFlash; $form.Activate() } catch {} })
    $bRep = New-DarkButton 'Laatste flashsale opnieuw' 16 0 296 48
    $bRep.Anchor = 'Left,Right,Bottom'; $bRep.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
    $bRep.add_Click({ if (-not $script:FlashActive) { Apply-FlashSetup (Load-JsonFile $FlashLastPath); Update-BigFlash $true } })
    $bStart = New-DarkButton 'START FLASHSALE' 16 0 296 52
    $bStart.Anchor = 'Left,Right,Bottom'; $bStart.BackColor = [System.Drawing.Color]::FromArgb(34, 139, 34); $bStart.ForeColor = [System.Drawing.Color]::White
    $bStart.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(120, 200, 120); $bStart.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
    $bStart.add_Click({ if (-not $script:FlashActive) { Start-Flash; Update-BigFlash $true } })
    $P.Pick = $bPick; $P.Repeat = $bRep; $P.Start = $bStart

    $fp.Controls.AddRange(@($t, $clock, $info, $lp, $cmb, $ld) + $durs + @($ls, $lst, $bPick, $bRep, $bStart, $bUp))
    $fp.add_Resize({
        param($s, $e)
        $h = $s.ClientSize.Height
        $script:BigFlash.Start.Top = $h - 66
        $script:BigFlash.Repeat.Top = $h - 124
        $script:BigFlash.Pick.Top = $h - 166
        $script:BigFlash.List.Height = [Math]::Max(40, $h - 166 - 12 - 334)
    })
    $script:BigFlash = $P
    $P.Sig = ''
    return $fp
}

function Update-BigFlash([bool]$force = $false) {
    $P = $script:BigFlash
    if (-not $P -or -not $script:BigForm -or $script:BigForm.IsDisposed) { return }
    try {
        $P.Upd.Visible = [bool]$script:UpdateAvailable
        $P.Clock.Text = $lblFClock.Text; $P.Clock.ForeColor = $lblFClock.ForeColor
        $P.Info.Text = $lblFInfo.Text
        $active = [bool]$script:FlashActive
        # presets spiegelen
        $names = @(); foreach ($it in $cmbFPreset.Items) { $names += [string]$it }
        $cur = @(); foreach ($it in $P.Preset.Items) { $cur += [string]$it }
        if (($names -join '|') -ne ($cur -join '|')) { $P.Preset.Items.Clear(); foreach ($n in $names) { [void]$P.Preset.Items.Add($n) }; if ($P.Preset.Items.Count -gt 0) { $P.Preset.SelectedIndex = 0 } }
        $P.Preset.Enabled = -not $active
        foreach ($b in $P.Durs) {
            $sel = ([int]$b.Tag -eq [int]$script:FlashMinutesSel)
            $b.BackColor = if ($sel) { [System.Drawing.Color]::FromArgb(196, 146, 48) } else { [System.Drawing.Color]::FromArgb(30, 24, 20) }
            $b.ForeColor = if ($sel) { [System.Drawing.Color]::FromArgb(20, 14, 8) } else { [System.Drawing.Color]::FromArgb(240, 230, 210) }
            $b.Enabled = -not $active
        }
        # producten
        $lines = @()
        if ($active) {
            foreach ($it in @($script:FlashActive.Items)) {
                $pr = ''; try { $pr = Fmt-Eur ([decimal]::Parse([string]$it.FlashDec, $Inv)) } catch {}
                $lines += ("{0}   {1}" -f $pr, $it.Title)
            }
        } else {
            foreach ($r in @(Get-SelectedFlashRows)) {
                $f = Parse-UserPrice $r.Cells['Flash'].Value
                $pr = if ($null -ne $f) { Fmt-Eur $f } else { '(geen prijs)' }
                $lines += ("{0}   {1}" -f $pr, $r.Tag.Title)
            }
            if ($lines.Count -eq 0) { $lines = @('Nog niets gekozen. Kies een preset of', 'klik op "Producten kiezen".') }
        }
        $sig = ($lines -join "`n")
        if ($force -or $sig -ne $P.Sig) { $P.List.BeginUpdate(); $P.List.Items.Clear(); foreach ($l in $lines) { [void]$P.List.Items.Add($l) }; $P.List.EndUpdate(); $P.Sig = $sig }
        $P.Repeat.Text = $btnFRepeat.Text; $P.Repeat.Enabled = $btnFRepeat.Enabled -and -not $active
        $P.Start.Enabled = -not $active
        $P.Start.Text = if ($active) { 'FLASHSALE LOOPT' } else { 'START FLASHSALE' }
        $P.Start.BackColor = if ($active) { [System.Drawing.Color]::FromArgb(70, 60, 40) } else { [System.Drawing.Color]::FromArgb(34, 139, 34) }
    } catch { Write-Log "Flashpaneel bijwerken mislukt: $_" }
}

function New-BigScreen {
    if ($script:BigForm -and -not $script:BigForm.IsDisposed) { $script:BigForm.Activate(); return }
    $bf = New-Object System.Windows.Forms.Form
    $bf.Text = 'Wachtrij - The TCG Plug'; $bf.BackColor = [System.Drawing.Color]::FromArgb(10, 8, 10)
    $bf.Size = New-Object System.Drawing.Size(1430, 760); $bf.StartPosition = 'CenterScreen'; $bf.KeyPreview = $true
    $bf.MinimumSize = New-Object System.Drawing.Size(960, 560)
    try { $bf.GetType().GetProperty('DoubleBuffered', [Reflection.BindingFlags]'NonPublic,Instance').SetValue($bf, $true, $null) } catch {}
    $fpanel = New-BigFlashPanel
    $bf.Controls.Add($fpanel)
    $fpanel.Visible = ($script:Config.BigFlashPanel -ne $false)
    $bf.add_Paint({ param($s, $e)
        try {
            $w = $s.ClientSize.Width
            if ($script:BigFlash -and $script:BigFlash.Panel.Visible) { $w -= $script:BigFlash.Panel.Width }
            Draw-Big $e.Graphics (New-Object System.Drawing.Size($w, $s.ClientSize.Height))
        } catch { Write-Log "Groot scherm tekenen mislukt: $_" } })
    if (-not $script:BigTimer) {
        $script:BigTimer = New-Object System.Windows.Forms.Timer; $script:BigTimer.Interval = 700
        $script:BigTimer.add_Tick({ if ($script:BigForm -and -not $script:BigForm.IsDisposed) { Update-BigFlash } })
    }
    $bf.add_FormClosed({ $script:BigTimer.Stop(); $script:BigFlash = $null })
    $script:BigTimer.Start()
    $bf.add_Resize({ param($s, $e) $s.Invalidate() })
    $bf.add_KeyDown({ param($s, $e)
        if ($s.ActiveControl -is [System.Windows.Forms.ComboBox] -and @('Left','Right','Up','Down','Space') -contains [string]$e.KeyCode) { return }
        if ($e.KeyCode -eq 'F9') {
            if ($script:BigFlash) { $script:BigFlash.Panel.Visible = -not $script:BigFlash.Panel.Visible; $script:Config.BigFlashPanel = $script:BigFlash.Panel.Visible; Save-Config; $s.Invalidate() }
            $e.Handled = $true; return
        }
        if (@('Next','Right','Space','Prior','Left') -contains [string]$e.KeyCode) { $e.SuppressKeyPress = $true }
        switch ($e.KeyCode) {
            'Next' { if (-not $script:HotkeysOn) { Move-Queue 1 }; $e.Handled = $true }
            'Right' { Move-Queue 1; $e.Handled = $true }
            'Space' { Move-Queue 1; $e.Handled = $true }
            'Prior' { if (-not $script:HotkeysOn) { Move-Queue -1 }; $e.Handled = $true }
            'Left' { Move-Queue -1; $e.Handled = $true }
            'F11' {
                if ($s.FormBorderStyle -eq 'None') { $s.FormBorderStyle = 'Sizable'; $s.WindowState = 'Normal' }
                else { $s.FormBorderStyle = 'None'; $s.WindowState = 'Maximized' }
                $e.Handled = $true }
            'Escape' { if ($s.FormBorderStyle -eq 'None') { $s.FormBorderStyle = 'Sizable'; $s.WindowState = 'Normal' } }
        }
    })
    $script:BigForm = $bf
    $bf.Show()
    Update-BigFlash $true
    Refresh-Queue
}

function Refresh-Queue {
    try {
        $cur = Get-QueueCurrent
        $wait = Get-QueueWaiting
        if ($cur) { $lblQName.Text = [string]$cur.Buyer; $lblQName.ForeColor = [System.Drawing.Color]::White; $lblQItems.Text = (@($cur.Items) -join '   ' + [char]0x2022 + '   ') }
        elseif (($wait | Measure-Object).Count -gt 0) { $lblQName.Text = 'Klik op VOLGENDE'; $lblQName.ForeColor = $ThGold; $lblQItems.Text = 'Als eerste aan de beurt: ' + [string](@($wait)[0].Buyer) + '  (het label komt bij Volgende)' }
        else { $lblQName.Text = 'Niemand aan de beurt'; $lblQName.ForeColor = $ThDim; $lblQItems.Text = 'Betaalde verkopen komen hier vanzelf binnen.' }
        $lblQNextHdr.Text = 'DAARNA  (' + ($wait | Measure-Object).Count + ')'
        $listQ.BeginUpdate(); $listQ.Items.Clear()
        $n = 1
        foreach ($q in $wait) {
            $it = New-Object System.Windows.Forms.ListViewItem([string]$n)
            [void]$it.SubItems.Add([string]$q.Buyer)
            [void]$it.SubItems.Add((@($q.Items) -join '  |  '))
            $t = ''; try { $t = ([DateTime]::Parse([string]$q.Time)).ToString('HH:mm') } catch {}
            [void]$it.SubItems.Add($t)
            [void]$listQ.Items.Add($it); $n++
        }
        $listQ.EndUpdate(); Fit-QueueColumns
        $tabQueue.Text = "Wachtrij ($($wait.Count))"
        if ($script:BigForm -and -not $script:BigForm.IsDisposed) { $script:BigForm.Invalidate() }
        Write-ObsFiles $cur $wait
    } catch { Write-Log "Wachtrij bijwerken mislukt: $_" }
}

# --- clicker overal laten werken (globale sneltoetsen) ---
$script:HotkeysOn = $false
$script:HotWin = $null
try {
    Add-Type -ReferencedAssemblies System.Windows.Forms -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
public class TcgHotKeys : NativeWindow, IDisposable {
    [DllImport("user32.dll")] static extern bool RegisterHotKey(IntPtr h, int id, uint mod, uint vk);
    [DllImport("user32.dll")] static extern bool UnregisterHotKey(IntPtr h, int id);
    public event Action<int> Pressed;
    public TcgHotKeys() { CreateHandle(new CreateParams()); }
    public bool Register(int id, uint vk) { return RegisterHotKey(this.Handle, id, 0, vk); }
    public void UnregisterAll() { UnregisterHotKey(this.Handle, 1); UnregisterHotKey(this.Handle, 2); }
    protected override void WndProc(ref Message m) {
        if (m.Msg == 0x0312 && Pressed != null) { Pressed(m.WParam.ToInt32()); }
        base.WndProc(ref m);
    }
    public void Dispose() { UnregisterAll(); DestroyHandle(); }
}
"@ -ErrorAction Stop
} catch { Write-Log "Sneltoetsen niet beschikbaar: $_" }

function Set-Hotkeys([bool]$on) {
    try {
        if ($script:HotWin) { $script:HotWin.UnregisterAll() }
        $script:HotkeysOn = $false
        if (-not $on) { return }
        if (-not $script:HotWin) {
            $script:HotWin = New-Object TcgHotKeys
            $script:HotWin.add_Pressed({ param($id) if ($id -eq 1) { Move-Queue 1 } elseif ($id -eq 2) { Move-Queue -1 } })
        }
        $ok1 = $script:HotWin.Register(1, 0x22)   # Page Down
        $ok2 = $script:HotWin.Register(2, 0x21)   # Page Up
        $script:HotkeysOn = ($ok1 -and $ok2)
        if (-not $script:HotkeysOn) {
            [System.Windows.Forms.MessageBox]::Show('Page Up / Page Down zijn al in gebruik door een ander programma. De clicker werkt dan alleen als het wachtrij-scherm actief is.', 'Clicker') | Out-Null
        }
    } catch { Write-Log "Sneltoetsen instellen mislukt: $_" }
}

$btnQNext.add_Click({ Move-Queue 1 })
$btnQPrev.add_Click({ Move-Queue -1 })
$btnQBig.add_Click({ New-BigScreen })
$btnQClear.add_Click({
    $a = [System.Windows.Forms.MessageBox]::Show('Weet je zeker dat je de hele wachtrij wilt leegmaken?', 'Wachtrij leegmaken', 'YesNo', 'Warning')
    if ($a -eq 'Yes') { $script:Queue.Clear(); $script:QIndex = -1; Save-Queue; Refresh-Queue }
})
$chkQKeys.add_CheckedChanged({ $script:Config.QueueHotkeys = $chkQKeys.Checked; Save-Config; Set-Hotkeys $chkQKeys.Checked })
$form.add_FormClosing({ Save-Queue; try { if ($script:HotWin) { $script:HotWin.Dispose() } } catch {} ; try { if ($script:BigForm -and -not $script:BigForm.IsDisposed) { $script:BigForm.Close() } } catch {} })
$form.add_Shown({ Ensure-Overlay; Refresh-Queue; if ($chkQKeys.Checked) { Set-Hotkeys $true } })


# ---------- OBS: wisselen tussen hit counter en banner ----------
$script:Obs = $null
$script:ObsReqId = 0
$script:ObsShown = ''
$script:ObsNextSwitch = [DateTime]::MaxValue

function Get-ObsPassword {
    if (-not $script:Config.ObsPassEnc) { return '' }
    try {
        $ss = $script:Config.ObsPassEnc | ConvertTo-SecureString
        $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss)
        try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
    } catch { return '' }
}
function Set-ObsPassword([string]$pw) {
    if (-not $pw) { $script:Config.ObsPassEnc = ''; return }
    $script:Config.ObsPassEnc = ConvertFrom-SecureString (ConvertTo-SecureString $pw -AsPlainText -Force)
}
function Obs-Close {
    try { if ($script:Obs) { $script:Obs.Dispose() } } catch {}
    $script:Obs = $null
}
function Obs-Send($obj) {
    $json = ConvertTo-Json -InputObject $obj -Depth 8 -Compress
    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
    $t = $script:Obs.SendAsync([System.ArraySegment[byte]]::new($bytes), [System.Net.WebSockets.WebSocketMessageType]::Text, $true, [Threading.CancellationToken]::None)
    if (-not $t.Wait(3000)) { Obs-Close; throw 'OBS reageert niet.' }
}
function Obs-Receive([int]$ms) {
    $buf = New-Object byte[] 65536
    $acc = New-Object System.IO.MemoryStream
    do {
        $t = $script:Obs.ReceiveAsync([System.ArraySegment[byte]]::new($buf), [Threading.CancellationToken]::None)
        if (-not $t.Wait($ms)) { Obs-Close; throw 'Geen antwoord van OBS.' }
        $res = $t.Result
        if ($res.MessageType -eq [System.Net.WebSockets.WebSocketMessageType]::Close) { Obs-Close; throw 'OBS heeft de verbinding geweigerd (klopt het wachtwoord?).' }
        $acc.Write($buf, 0, $res.Count)
    } while (-not $res.EndOfMessage)
    return ([Text.Encoding]::UTF8.GetString($acc.ToArray()) | ConvertFrom-Json)
}
function Obs-Connect {
    Obs-Close
    $ws = New-Object System.Net.WebSockets.ClientWebSocket
    $ws.Options.AddSubProtocol('obswebsocket.json')
    $port = [int]$script:Config.ObsPort; if ($port -le 0) { $port = 4455 }
    try { [void]$ws.ConnectAsync([Uri]"ws://127.0.0.1:$port", [Threading.CancellationToken]::None).Wait(3000) } catch {}
    if ($ws.State -ne [System.Net.WebSockets.WebSocketState]::Open) {
        try { $ws.Dispose() } catch {}
        throw "OBS is niet bereikbaar. Staat OBS aan, en staat de WebSocket-server aan (Extra > WebSocket-serverinstellingen, poort $port)?"
    }
    $script:Obs = $ws
    $hello = Obs-Receive 3000
    $ident = @{ op = 1; d = @{ rpcVersion = 1; eventSubscriptions = 0 } }
    if ($hello.d.authentication) {
        $pw = Get-ObsPassword
        if (-not $pw) { Obs-Close; throw 'OBS vraagt om een wachtwoord. Vul het OBS-wachtwoord in op dit tabblad.' }
        $sha = [Security.Cryptography.SHA256]::Create()
        $s1 = [Convert]::ToBase64String($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($pw + [string]$hello.d.authentication.salt)))
        $ident.d.authentication = [Convert]::ToBase64String($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($s1 + [string]$hello.d.authentication.challenge)))
    }
    Obs-Send $ident
    $r = Obs-Receive 3000
    if ($r.op -ne 2) { Obs-Close; throw 'Verbinden met OBS mislukt (klopt het wachtwoord?).' }
}
function Obs-Request([string]$type, $data) {
    if (-not $script:Obs -or $script:Obs.State -ne [System.Net.WebSockets.WebSocketState]::Open) { Obs-Connect }
    $script:ObsReqId++; $id = "tcg$($script:ObsReqId)"
    $d = @{ requestType = $type; requestId = $id }
    if ($null -ne $data) { $d.requestData = $data }
    Obs-Send @{ op = 6; d = $d }
    for ($i = 0; $i -lt 10; $i++) {
        $m = Obs-Receive 3000
        if ($m.op -eq 7 -and $m.d.requestId -eq $id) {
            if (-not $m.d.requestStatus.result) { throw ("OBS: " + [string]$m.d.requestStatus.comment) }
            return $m.d.responseData
        }
    }
    throw 'Geen antwoord van OBS.'
}
function Get-ObsScene { return [string](Obs-Request 'GetCurrentProgramScene' $null).currentProgramSceneName }

function Set-OverlayShown([string]$which, [bool]$quiet = $false) {
    try {
        $hit = [string]$cmbObsHit.Text; $ban = [string]$cmbObsBan.Text; $brk = [string]$cmbObsBreak.Text
        if (-not $hit -or -not $ban) { throw 'Kies eerst welke bron de hit counter is en welke de banner.' }
        if ($which -eq 'break' -and -not $brk) { throw "Kies eerst welke bron de break-overlay is (tabblad 'OBS / afstand')." }
        $scene = Get-ObsScene
        $ids = @{}
        $ids['hit'] = [int](Obs-Request 'GetSceneItemId' @{ sceneName = $scene; sourceName = $hit }).sceneItemId
        $ids['banner'] = [int](Obs-Request 'GetSceneItemId' @{ sceneName = $scene; sourceName = $ban }).sceneItemId
        if ($brk) {
            try { $ids['break'] = [int](Obs-Request 'GetSceneItemId' @{ sceneName = $scene; sourceName = $brk }).sceneItemId }
            catch { if ($which -eq 'break') { throw "De break-overlay '$brk' staat niet in de scene '$scene'." } }
        }
        # eerst de nieuwe aan, dan de andere uit: zo is er nooit een leeg gat
        [void](Obs-Request 'SetSceneItemEnabled' @{ sceneName = $scene; sceneItemId = $ids[$which]; sceneItemEnabled = $true })
        foreach ($k in @($ids.Keys)) { if ($k -ne $which) { [void](Obs-Request 'SetSceneItemEnabled' @{ sceneName = $scene; sceneItemId = $ids[$k]; sceneItemEnabled = $false }) } }
        $script:ObsShown = $which
        $nm = @{ hit = 'HIT COUNTER'; banner = 'BANNER'; break = 'BREAK-OVERLAY' }[$which]
        $lblObsState.Text = 'Verbonden met OBS (scene: ' + $scene + ').  Nu in beeld: ' + $nm
        $lblObsState.ForeColor = $ThGreenText
        $gold = [System.Drawing.Color]::FromArgb(232, 190, 92)
        $btnObsHit.BackColor = if ($which -eq 'hit') { $gold } else { $ThDark }
        $btnObsBan.BackColor = if ($which -eq 'banner') { $gold } else { $ThDark }
        $btnObsBreak.BackColor = if ($which -eq 'break') { $gold } else { $ThDark }
        return $true
    } catch {
        $lblObsState.Text = 'Wisselen mislukt: ' + $_.Exception.Message
        $lblObsState.ForeColor = $ThRed
        Write-Log "OBS wisselen mislukt: $_"
        if (-not $quiet) { [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'OBS') | Out-Null }
        return $false
    }
}

function Load-ObsSources {
    try {
        $scene = Get-ObsScene
        $items = @((Obs-Request 'GetSceneItemList' @{ sceneName = $scene }).sceneItems | ForEach-Object { [string]$_.sourceName })
        foreach ($c in @($cmbObsHit, $cmbObsBan, $cmbObsBreak)) {
            $keep = $c.Text; $c.Items.Clear(); foreach ($n in $items) { [void]$c.Items.Add($n) }; $c.Text = $keep
        }
        if (-not $cmbObsHit.Text) { $g = $items | Where-Object { $_ -match '(?i)hit' } | Select-Object -First 1; if ($g) { $cmbObsHit.Text = $g } }
        if (-not $cmbObsBan.Text) { $g = $items | Where-Object { $_ -match '(?i)banner|reclame' } | Select-Object -First 1; if ($g) { $cmbObsBan.Text = $g } }
        if (-not $cmbObsBreak.Text) { $g = $items | Where-Object { $_ -match '(?i)break|overlay' } | Select-Object -First 1; if ($g) { $cmbObsBreak.Text = $g } }
        $lblObsState.Text = "Verbonden met OBS (scene: $scene). $($items.Count) bronnen gevonden."
        $lblObsState.ForeColor = $ThGreenText
    } catch {
        $lblObsState.Text = 'Niet verbonden: ' + $_.Exception.Message
        $lblObsState.ForeColor = $ThRed
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'OBS') | Out-Null
    }
}

# --- tabblad ---
$tabObs = New-Object System.Windows.Forms.TabPage; $tabObs.Text = 'OBS / afstand'
[void]$tabs.TabPages.Add($tabObs)
function New-L($t, $x, $y) { $l = New-Object System.Windows.Forms.Label; $l.Text = $t; $l.Location = New-Object System.Drawing.Point($x, $y); $l.AutoSize = $true; return $l }

$lblObsState = New-Object System.Windows.Forms.Label; $lblObsState.Location = New-Object System.Drawing.Point(12, 10); $lblObsState.Size = New-Object System.Drawing.Size(840, 22)
$lblObsState.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold); $lblObsState.Text = 'Nog niet verbonden met OBS.'; $lblObsState.ForeColor = $ThDim

$btnObsHit = New-Object System.Windows.Forms.Button; $btnObsHit.Text = 'TOON HIT COUNTER'; $btnObsHit.Location = New-Object System.Drawing.Point(12, 40); $btnObsHit.Size = New-Object System.Drawing.Size(270, 64)
$btnObsHit.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
$btnObsBan = New-Object System.Windows.Forms.Button; $btnObsBan.Text = 'TOON BANNER'; $btnObsBan.Location = New-Object System.Drawing.Point(292, 40); $btnObsBan.Size = New-Object System.Drawing.Size(270, 64)
$btnObsBan.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
$btnObsBreak = New-Object System.Windows.Forms.Button; $btnObsBreak.Text = 'TOON BREAK-OVERLAY'; $btnObsBreak.Location = New-Object System.Drawing.Point(572, 40); $btnObsBreak.Size = New-Object System.Drawing.Size(280, 64)
$btnObsBreak.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)

$grpObs = New-Object System.Windows.Forms.GroupBox; $grpObs.Text = 'Instellingen (eenmalig)'; $grpObs.Location = New-Object System.Drawing.Point(12, 118); $grpObs.Size = New-Object System.Drawing.Size(840, 164)
$cmbObsHit = New-Object System.Windows.Forms.ComboBox; $cmbObsHit.Location = New-Object System.Drawing.Point(150, 24); $cmbObsHit.Size = New-Object System.Drawing.Size(230, 26); $cmbObsHit.Text = [string]$script:Config.ObsHitSource
$cmbObsBan = New-Object System.Windows.Forms.ComboBox; $cmbObsBan.Location = New-Object System.Drawing.Point(150, 58); $cmbObsBan.Size = New-Object System.Drawing.Size(230, 26); $cmbObsBan.Text = [string]$script:Config.ObsBanSource
$btnObsLoad = New-Object System.Windows.Forms.Button; $btnObsLoad.Text = 'Verbinden + bronnen ophalen'; $btnObsLoad.Location = New-Object System.Drawing.Point(150, 126); $btnObsLoad.Size = New-Object System.Drawing.Size(230, 28)
$cmbObsBreak = New-Object System.Windows.Forms.ComboBox; $cmbObsBreak.Location = New-Object System.Drawing.Point(150, 92); $cmbObsBreak.Size = New-Object System.Drawing.Size(230, 26); $cmbObsBreak.Text = [string]$script:Config.ObsBreakSource
$txtObsPort = New-Object System.Windows.Forms.TextBox; $txtObsPort.Location = New-Object System.Drawing.Point(560, 24); $txtObsPort.Size = New-Object System.Drawing.Size(80, 26); $txtObsPort.Text = [string]$script:Config.ObsPort
$txtObsPw = New-Object System.Windows.Forms.TextBox; $txtObsPw.Location = New-Object System.Drawing.Point(560, 58); $txtObsPw.Size = New-Object System.Drawing.Size(230, 26); $txtObsPw.UseSystemPasswordChar = $true
if ($script:Config.ObsPassEnc) { $txtObsPw.Text = '********' }
$grpObs.Controls.AddRange(@((New-L 'Bron hit counter:' 12 27), $cmbObsHit, (New-L 'Bron banner:' 12 61), $cmbObsBan, (New-L 'Bron break-overlay:' 12 95), $cmbObsBreak, $btnObsLoad, (New-L 'OBS-poort:' 420 27), $txtObsPort, (New-L 'OBS-wachtwoord:' 420 61), $txtObsPw))

$grpVolg = New-Object System.Windows.Forms.GroupBox; $grpVolg.Text = 'Volgdoel in de banner (0 bij doel = slide uit)'; $grpVolg.Location = New-Object System.Drawing.Point(12, 290); $grpVolg.Size = New-Object System.Drawing.Size(840, 84)
$numVolg = New-Object System.Windows.Forms.NumericUpDown; $numVolg.Location = New-Object System.Drawing.Point(110, 32); $numVolg.Size = New-Object System.Drawing.Size(110, 26); $numVolg.Maximum = 10000000; $numVolg.Value = [decimal][int]$script:Config.FollowCount
$numDoel = New-Object System.Windows.Forms.NumericUpDown; $numDoel.Location = New-Object System.Drawing.Point(300, 32); $numDoel.Size = New-Object System.Drawing.Size(110, 26); $numDoel.Maximum = 10000000; $numDoel.Value = [decimal][int]$script:Config.FollowGoal
$txtVolgPl = New-Object System.Windows.Forms.TextBox; $txtVolgPl.Location = New-Object System.Drawing.Point(500, 32); $txtVolgPl.Size = New-Object System.Drawing.Size(120, 26); $txtVolgPl.Text = [string]$script:Config.FollowPlatform
$btnVolg = New-Object System.Windows.Forms.Button; $btnVolg.Text = 'Opslaan + in beeld'; $btnVolg.Location = New-Object System.Drawing.Point(640, 30); $btnVolg.Size = New-Object System.Drawing.Size(180, 30)
$grpVolg.Controls.AddRange(@((New-L 'Volgers nu:' 12 35), $numVolg, (New-L 'Doel:' 250 35), $numDoel, (New-L 'Platform:' 430 35), $txtVolgPl, $btnVolg))
function Set-Follow([int]$n, [int]$goal) {
    $script:Config.FollowCount = [Math]::Max(0, $n); $script:Config.FollowGoal = [Math]::Max(0, $goal); Save-Config
    try { $numVolg.Value = [decimal]$script:Config.FollowCount; $numDoel.Value = [decimal]$script:Config.FollowGoal } catch {}
    try { Refresh-Queue } catch {}
    Write-Log ("Volgdoel: {0} / {1}" -f $script:Config.FollowCount, $script:Config.FollowGoal)
}
$btnVolg.add_Click({ $p = $txtVolgPl.Text.Trim(); if (-not $p) { $p = 'Whatnot' }; $script:Config.FollowPlatform = $p; Set-Follow ([int]$numVolg.Value) ([int]$numDoel.Value); Set-Status 'Volgdoel bijgewerkt in de banner' 'ok' })
$lblObsHelp = New-Object System.Windows.Forms.Label; $lblObsHelp.Location = New-Object System.Drawing.Point(12, 380); $lblObsHelp.Size = New-Object System.Drawing.Size(840, 96); $lblObsHelp.ForeColor = $ThDim
$lblObsHelp.Text = "Eenmalig in OBS: Extra > WebSocket-serverinstellingen > 'WebSocket-server inschakelen' aanvinken. Klik op 'Toon verbindingsgegevens' en neem poort en wachtwoord hier over.`r`nZet de hit counter, de banner en de break-overlay (Browser-bron, 1080 x 1920) als bronnen in dezelfde scene, op de plek waar ze moeten komen (niet in een groep). Tip: rechtsklik op een bron > Weergaveovergang > Vervagen, dan wisselen ze met een mooie fade."

$tabObs.Controls.AddRange(@($lblObsState, $btnObsHit, $btnObsBan, $btnObsBreak, $grpObs, $grpVolg, $lblObsHelp))
function Save-ObsSettings {
    $script:Config.ObsHitSource = $cmbObsHit.Text; $script:Config.ObsBanSource = $cmbObsBan.Text; $script:Config.ObsBreakSource = $cmbObsBreak.Text
    $p = 0; [void][int]::TryParse($txtObsPort.Text, [ref]$p); if ($p -le 0) { $p = 4455 }; $script:Config.ObsPort = $p
    if ($txtObsPw.Text -ne '********') { Set-ObsPassword $txtObsPw.Text; if ($txtObsPw.Text) { $txtObsPw.Text = '********' } }
    Save-Config
}
$btnObsLoad.add_Click({ Save-ObsSettings; Obs-Close; Load-ObsSources; Save-ObsSettings })

# ---------- Nieuwe banner van GitHub in OBS zetten ----------
function Get-RepoParts {
    $u = ([string]$script:Config.UpdateUrl).Trim().TrimEnd('/')
    if ($u -match 'github\.com/([^/]+)/([^/\.]+)') { return @($Matches[1], $Matches[2]) }
    if ($u -match 'raw\.githubusercontent\.com/([^/]+)/([^/]+)/') { return @($Matches[1], $Matches[2]) }
    return $null
}
function Get-BannerCurrent([string]$ban) {
    $cur = (Obs-Request 'GetInputSettings' @{ inputName = $ban }).inputSettings
    $w = 800; $h = 600
    if ($cur.width) { $w = [int]$cur.width }; if ($cur.height) { $h = [int]$cur.height }
    return [pscustomobject]@{ File = [string]$cur.local_file; W = $w; H = $h }
}
function Set-BannerSource([string]$ban, [string]$file, [int]$w, [int]$h) {
    [void](Obs-Request 'SetInputSettings' @{ inputName = $ban; inputSettings = @{ is_local_file = $true; local_file = $file; width = $w; height = $h }; overlay = $true })
    try { [void](Obs-Request 'PressInputPropertiesButton' @{ inputName = $ban; propertyName = 'refreshnocache' }) } catch {}
}
function Restore-PreviousBanner {
    try {
        $ban = [string]$cmbObsBan.Text
        if (-not $ban) { throw 'Er is nog geen bron gekozen voor de banner.' }
        $prev = [string]$script:Config.PrevBanner
        if (-not $prev) { throw 'Er is nog geen vorige banner bewaard.' }
        $pp = $prev.Split('|'); $pFile = $pp[0]; $pW = [int]$pp[1]; $pH = [int]$pp[2]
        if (-not (Test-Path $pFile)) { throw 'Het bestand van de vorige banner bestaat niet meer.' }
        $dir = Join-Path $PSScriptRoot 'Banners'
        $main = Join-Path $dir 'banner.html'; $old = Join-Path $dir 'banner_vorige.html'
        $cur = Get-BannerCurrent $ban
        if ($cur.File -eq $main -and $pFile -eq $old) {
            # Beide in onze map: de twee bestanden omwisselen
            $tmp = Join-Path $dir 'banner_wissel.tmp'
            Copy-Item $main $tmp -Force; Copy-Item $old $main -Force; Move-Item $tmp $old -Force
            Set-BannerSource $ban $main $pW $pH
        } else {
            Set-BannerSource $ban $pFile $pW $pH
        }
        $script:Config.PrevBanner = $(if ($cur.File -eq $main -and $pFile -eq $old) { "$old|$($cur.W)|$($cur.H)" } else { "$($cur.File)|$($cur.W)|$($cur.H)" })
        $script:Config.BannerUpdated = (Get-Date).ToString('dd-MM HH:mm') + ' (vorige teruggezet)'; Save-Config
        $msg = 'Vorige banner staat weer in beeld'
        try { $lblObsState.Text = $msg; $lblObsState.ForeColor = $ThGreenText } catch {}
        Write-Log $msg
        return $msg
    } catch {
        Write-Log "Vorige banner terugzetten mislukt: $_"
        try { $lblObsState.Text = 'Terugzetten mislukt: ' + $_.Exception.Message; $lblObsState.ForeColor = $ThRed } catch {}
        return 'Terugzetten mislukt: ' + $_.Exception.Message
    }
}

function Update-BannerFromGitHub([bool]$quiet = $true) {
    try {
        $rp = Get-RepoParts
        if (-not $rp) { throw 'Geen GitHub-adres ingesteld.' }
        $ban = [string]$cmbObsBan.Text
        if (-not $ban) { throw 'Er is nog geen bron gekozen voor de banner (tabblad OBS / afstand).' }
        # Altijd de nieuwste versie: via de GitHub-API, niet via een cache
        $r = Invoke-WebRequest -Uri "https://api.github.com/repos/$($rp[0])/$($rp[1])/contents/banner.html" -UseBasicParsing -TimeoutSec 60 -Headers @{ Accept = 'application/vnd.github.raw'; 'User-Agent' = 'TCGPlug-Tool' }
        $bytes = $r.RawContentStream.ToArray()
        $text = [Text.Encoding]::UTF8.GetString($bytes)
        if ($text -notmatch '(?i)<html') { throw 'banner.html op GitHub is geen geldige banner.' }
        $dir = Join-Path $PSScriptRoot 'Banners'
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
        $path = Join-Path $dir 'banner.html'
        # Huidige banner onthouden, zodat je terug kunt
        try {
            $cur = Get-BannerCurrent $ban
            if ($cur.File) {
                if ($cur.File -eq $path -and (Test-Path $path)) {
                    $old = Join-Path $dir 'banner_vorige.html'; Copy-Item $path $old -Force
                    $script:Config.PrevBanner = "$old|$($cur.W)|$($cur.H)"
                } else { $script:Config.PrevBanner = "$($cur.File)|$($cur.W)|$($cur.H)" }
            }
        } catch { Write-Log "Vorige banner onthouden mislukt: $_" }
        [System.IO.File]::WriteAllBytes($path, $bytes)
        $settings = @{ is_local_file = $true; local_file = $path }
        if ($text -match 'name="obs-size"\s+content="(\d+)x(\d+)"') { $settings.width = [int]$Matches[1]; $settings.height = [int]$Matches[2] }
        [void](Obs-Request 'SetInputSettings' @{ inputName = $ban; inputSettings = $settings; overlay = $true })
        try { [void](Obs-Request 'PressInputPropertiesButton' @{ inputName = $ban; propertyName = 'refreshnocache' }) } catch {}
        $script:Config.BannerUpdated = (Get-Date).ToString('dd-MM HH:mm'); Save-Config
        if ($script:Config.GiveawayHidden) { Set-GiveawayHidden $false }   # nieuwe banner = nieuwe giveaway weer tonen
        $msg = "Nieuwe banner staat erin ($($script:Config.BannerUpdated))"
        try { $lblObsState.Text = $msg; $lblObsState.ForeColor = $ThGreenText } catch {}
        Write-Log $msg
        return $msg
    } catch {
        $code = 0; try { $code = [int]$_.Exception.Response.StatusCode } catch {}
        $err = if ($code -eq 404) { 'Er staat nog geen banner.html op GitHub.' } else { $_.Exception.Message }
        Write-Log "Banner ophalen mislukt: $err"
        try { $lblObsState.Text = 'Banner ophalen mislukt: ' + $err; $lblObsState.ForeColor = $ThRed } catch {}
        if (-not $quiet) { [System.Windows.Forms.MessageBox]::Show("Banner ophalen mislukt:`n$err", 'Banner') | Out-Null }
        return "Banner ophalen mislukt: $err"
    }
}
$btnBanGet = New-Object System.Windows.Forms.Button; $btnBanGet.Text = 'Nieuwe banner ophalen'; $btnBanGet.Location = New-Object System.Drawing.Point(560, 40); $btnBanGet.Size = New-Object System.Drawing.Size(200, 64)
$btnBanGet.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnBanGet.add_Click({ Save-ObsSettings; [void](Update-BannerFromGitHub $false); Send-RemoteStatus 'Banner bijgewerkt' })
$tabObs.Controls.Add($btnBanGet)
$btnBanPrev = New-Object System.Windows.Forms.Button; $btnBanPrev.Text = 'Vorige banner terug'; $btnBanPrev.Location = New-Object System.Drawing.Point(768, 40); $btnBanPrev.Size = New-Object System.Drawing.Size(100, 64)
$btnBanPrev.add_Click({ Save-ObsSettings; $m = Restore-PreviousBanner; if ($m -like 'Terugzetten mislukt*') { [System.Windows.Forms.MessageBox]::Show($m, 'Banner') | Out-Null }; Send-RemoteStatus $m })
$tabObs.Controls.Add($btnBanPrev)

$btnObsHit.add_Click({ Save-ObsSettings; [void](Set-OverlayShown 'hit'); Send-RemoteStatus })
$btnObsBan.add_Click({ Save-ObsSettings; [void](Set-OverlayShown 'banner'); Send-RemoteStatus })
$btnObsBreak.add_Click({ Save-ObsSettings; [void](Set-OverlayShown 'break'); Send-RemoteStatus })
$form.add_FormClosing({ Obs-Close })



# ---------- Afstandsbediening (telefoon/pc van Dennis) via het doorgeefluik ----------
# Opdrachten komen binnen op een privé-kanaal en worden alleen uitgevoerd als ze
# zijn ondertekend met de afstandsbedieningscode (HMAC), dus niemand anders kan ze sturen.
$RemoteTopic = 'tcgplug-sp-ymaj3jj7ahdh8mqrusz3'
# Sinds dec 2026 via ons eigen doorgeefluik op Cloudflare (ntfy.sh blokkeerde de telefoon en remde af)
$RemoteRelay = 'https://tcgplug-afstand.thetcgplug.workers.dev'
Add-Type -AssemblyName System.Net.Http
$script:Http = New-Object System.Net.Http.HttpClient
$script:Http.Timeout = [TimeSpan]::FromSeconds(20)
$script:RemoteTask = $null
$script:RemoteSince = [string][int64]([DateTimeOffset]::UtcNow.ToUnixTimeSeconds())
$script:RemoteLastStatus = [DateTime]::MinValue
$script:RemotePendingUpdate = $false

function Get-RemotePin {
    if (-not $script:Config.RemotePinEnc) { return '' }
    try {
        $ss = $script:Config.RemotePinEnc | ConvertTo-SecureString
        $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss)
        try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
    } catch { return '' }
}
function Test-RemoteSig([string]$cmd, [string]$ts, [string]$sig) {
    $pin = Get-RemotePin
    if (-not $pin) { return $false }
    $h = New-Object System.Security.Cryptography.HMACSHA256 -ArgumentList (,[Text.Encoding]::UTF8.GetBytes($pin))
    $exp = [Convert]::ToBase64String($h.ComputeHash([Text.Encoding]::UTF8.GetBytes("$cmd|$ts")))
    return ($exp -eq $sig)
}
function Send-RemoteStatus([string]$note = '') {
    try {
        $st = [ordered]@{
            v = $AppVersion; shown = $script:ObsShown; note = $note
            update = [string]$script:UpdateAvailable; flash = [bool]$script:FlashActive
            pending = [bool]$script:RemotePendingUpdate; time = (Get-Date).ToString('HH:mm:ss')
            pin = [bool](Get-RemotePin)
            banner = [string]$script:Config.BannerUpdated
            prev = [bool]$script:Config.PrevBanner
            volg = [int]$script:Config.FollowCount; doel = [int]$script:Config.FollowGoal
            single = [bool]$script:Config.SingleMode
            ga = [bool]$script:Config.GiveawayHidden
        }
        $body = New-Object System.Net.Http.StringContent((ConvertTo-Json $st -Compress), [Text.Encoding]::UTF8, 'text/plain')
        [void]$script:Http.PostAsync("$RemoteRelay/s", $body)
        $script:RemoteLastStatus = Get-Date
    } catch { Write-Log "Status versturen mislukt: $_" }
}
function Invoke-RemoteCommand([string]$cmd) {
    $script:RemoteFastUntil = (Get-Date).AddSeconds(90)
    Write-Log "Afstandsbediening: $cmd"
    switch ($cmd) {
        'hit'    { if (Set-OverlayShown 'hit' $true) { Send-RemoteStatus 'Hit counter staat in beeld' } else { Send-RemoteStatus ('Lukt niet: ' + $lblObsState.Text) } }
        'banner' { if (Set-OverlayShown 'banner' $true) { Send-RemoteStatus 'Banner staat in beeld' } else { Send-RemoteStatus ('Lukt niet: ' + $lblObsState.Text) } }
        'break'  { if (Set-OverlayShown 'break' $true) { Send-RemoteStatus 'Break-overlay staat in beeld' } else { Send-RemoteStatus ('Lukt niet: ' + $lblObsState.Text) } }
        'ping'   { Send-RemoteStatus 'Online' }
        'singleon'  { Set-SingleMode $true; Send-RemoteStatus 'Single show-modus AAN' }
        'singleoff' { Set-SingleMode $false; Send-RemoteStatus 'Single show-modus UIT (alles weer normaal)' }
        'gaoff' { Set-GiveawayHidden $true; Send-RemoteStatus 'Giveaway is uit de banner gehaald' }
        'gaon'  { Set-GiveawayHidden $false; Send-RemoteStatus 'Giveaway staat weer in de banner' }
        { $_ -like 'volg:*' } { $pp = $cmd.Split(':'); Set-Follow ([int]$pp[1]) ([int]$pp[2]); Send-RemoteStatus ('Volgdoel: ' + $pp[1] + ' / ' + $pp[2]) }
        'bannerupdate' { $m = Update-BannerFromGitHub $true; Send-RemoteStatus $m }
        'bannerprev'   { $m = Restore-PreviousBanner; Send-RemoteStatus $m }
        'update' {
            Check-Update $false
            if (-not $script:UpdateAvailable) { Send-RemoteStatus "Geen nieuwe versie gevonden (v$AppVersion)"; return }
            if ($script:FlashActive) { $script:RemotePendingUpdate = $true; Send-RemoteStatus 'Update volgt zodra de flashsale klaar is'; return }
            Send-RemoteStatus "Update naar v$($script:UpdateAvailable) wordt geinstalleerd..."
            Start-Sleep -Milliseconds 400
            Do-Update $script:UpdateAvailable $true
        }
    }
}
function Process-RemoteLines([string]$text) {
    foreach ($line in ($text -split "`n")) {
        if (-not $line.Trim()) { continue }
        try { $ev = $line | ConvertFrom-Json } catch { continue }
        if ($ev.id) { $script:RemoteSince = [string]$ev.id }
        if ($ev.event -ne 'message') { continue }
        # formaat: cmd|tijd|handtekening
        $parts = ([string]$ev.message).Split('|')
        if ($parts.Count -ne 3) { continue }
        $cmd = $parts[0]; $ts = $parts[1]; $sig = $parts[2]
        if ((@('hit', 'banner', 'break', 'update', 'ping', 'bannerupdate', 'bannerprev', 'singleon', 'singleoff', 'gaoff', 'gaon') -notcontains $cmd) -and ($cmd -notmatch '^volg:\d{1,8}:\d{1,8}$')) { continue }
        $tsn = [int64]0; if (-not [int64]::TryParse($ts, [ref]$tsn)) { continue }
        $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
        if ([Math]::Abs($now - $tsn) -gt 180) { Write-Log 'Afstandsbediening: verlopen opdracht genegeerd'; continue }
        if ($tsn -le [int64]$script:Config.RemoteLastTs) { continue }   # al uitgevoerd (geen herhaling)
        if (-not (Test-RemoteSig $cmd $ts $sig)) { Write-Log 'Afstandsbediening: opdracht met verkeerde code genegeerd'; continue }
        $script:Config.RemoteLastTs = $tsn; Save-Config
        Invoke-RemoteCommand $cmd
    }
}

$script:RemoteFastUntil = Get-Date
$remoteTimer = New-Object System.Windows.Forms.Timer; $remoteTimer.Interval = 1000
$script:RemoteNextPoll = Get-Date
$remoteTimer.add_Tick({
    try {
        if (-not (Get-RemotePin)) { return }
        if ($script:RemoteTask) {
            if (-not $script:RemoteTask.IsCompleted) { return }
            $t = $script:RemoteTask; $script:RemoteTask = $null
            if ($t.Status -eq 'RanToCompletion') { Process-RemoteLines $t.Result; $lblRemote.Text = 'Afstandsbediening: AAN - laatste controle ' + (Get-Date -Format 'HH:mm:ss'); $lblRemote.ForeColor = $ThGreenText }
            else { $lblRemote.Text = 'Afstandsbediening: geen verbinding, probeert opnieuw...'; $lblRemote.ForeColor = [System.Drawing.Color]::DarkOrange }
            # rustig controleren (elke 15 sec), na een opdracht even snel (3 sec) - te vaak vragen laat ntfy.sh het kanaal blokkeren
            $script:RemoteNextPoll = (Get-Date).AddSeconds($(if ((Get-Date) -lt $script:RemoteFastUntil) { 3 } else { 15 }))
        }
        if ((Get-Date) -ge $script:RemoteNextPoll) {
            $script:RemoteTask = $script:Http.GetStringAsync("$RemoteRelay/c/json?poll=1&since=$($script:RemoteSince)")
        }
        if ($script:RemotePendingUpdate -and -not $script:FlashActive -and $script:UpdateAvailable) { $script:RemotePendingUpdate = $false; Invoke-RemoteCommand 'update' }
        if (((Get-Date) - $script:RemoteLastStatus).TotalMinutes -ge 10) { Send-RemoteStatus 'Online' }
    } catch { Write-Log "Afstandsbediening: $_"; $script:RemoteTask = $null; $script:RemoteNextPoll = (Get-Date).AddSeconds(15) }
})

$grpRemote = New-Object System.Windows.Forms.GroupBox; $grpRemote.Text = 'Afstandsbediening'; $grpRemote.Location = New-Object System.Drawing.Point(12, 256); $grpRemote.Size = New-Object System.Drawing.Size(840, 84)
$txtPin = New-Object System.Windows.Forms.TextBox; $txtPin.Location = New-Object System.Drawing.Point(150, 24); $txtPin.Size = New-Object System.Drawing.Size(160, 26); $txtPin.UseSystemPasswordChar = $true
if ($script:Config.RemotePinEnc) { $txtPin.Text = '********' }
$btnPin = New-Object System.Windows.Forms.Button; $btnPin.Text = 'Opslaan'; $btnPin.Location = New-Object System.Drawing.Point(318, 22); $btnPin.Size = New-Object System.Drawing.Size(90, 28)
$lblRemote = New-Object System.Windows.Forms.Label; $lblRemote.Location = New-Object System.Drawing.Point(420, 27); $lblRemote.AutoSize = $true
$lblRemote.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$lblRemote.Text = if ($script:Config.RemotePinEnc) { 'Afstandsbediening: AAN' } else { 'Afstandsbediening: UIT (vul een code in)' }
$lblRemote.ForeColor = if ($script:Config.RemotePinEnc) { $ThGreenText } else { $ThDim }
$lblPinHelp = New-Object System.Windows.Forms.Label; $lblPinHelp.Location = New-Object System.Drawing.Point(12, 56); $lblPinHelp.Size = New-Object System.Drawing.Size(820, 22); $lblPinHelp.ForeColor = $ThDim
$lblPinHelp.Text = 'Kies een geheime code (minstens 6 tekens). Dezelfde code vul je één keer in op de afstandsbediening op je telefoon.'
$grpRemote.Controls.AddRange(@((New-L 'Afstandscode:' 12 27), $txtPin, $btnPin, $lblRemote, $lblPinHelp))
$tabObs.Controls.Add($grpRemote)
$btnPin.add_Click({
    if ($txtPin.Text -eq '********') { return }
    $pin = $txtPin.Text.Trim()
    if ($pin -and $pin.Length -lt 6) { [System.Windows.Forms.MessageBox]::Show('Gebruik minstens 6 tekens.', 'Afstandscode') | Out-Null; return }
    if ($pin) { $script:Config.RemotePinEnc = ConvertFrom-SecureString (ConvertTo-SecureString $pin -AsPlainText -Force); $txtPin.Text = '********'; $lblRemote.Text = 'Afstandsbediening: AAN'; $lblRemote.ForeColor = $ThGreenText }
    else { $script:Config.RemotePinEnc = ''; $lblRemote.Text = 'Afstandsbediening: UIT (vul een code in)'; $lblRemote.ForeColor = $ThDim }
    Save-Config; Send-RemoteStatus 'Code ingesteld'
})
$form.add_Shown({ $remoteTimer.Start(); if (Get-RemotePin) { Send-RemoteStatus 'Programma gestart' } })
# Na een update ook de nieuwste banner van GitHub in OBS zetten (als die anders is)
$bannerAfterTimer = New-Object System.Windows.Forms.Timer; $bannerAfterTimer.Interval = 6000
$bannerAfterTimer.add_Tick({
    $bannerAfterTimer.Stop()
    try {
        if (-not $script:Config.BannerAfterUpdate) { return }
        $script:Config.BannerAfterUpdate = $false; Save-Config
        $ban = [string]$cmbObsBan.Text
        if (-not $ban) { return }
        $rp = Get-RepoParts; if (-not $rp) { return }
        $r = Invoke-WebRequest -Uri "https://api.github.com/repos/$($rp[0])/$($rp[1])/contents/banner.html" -UseBasicParsing -TimeoutSec 60 -Headers @{ Accept = 'application/vnd.github.raw'; 'User-Agent' = 'TCGPlug-Tool' }
        $new = $r.RawContentStream.ToArray()
        $path = Join-Path (Join-Path $PSScriptRoot 'Banners') 'banner.html'
        $same = $false
        try { $cur = Get-BannerCurrent $ban; if ($cur.File -eq $path -and (Test-Path $path)) { $old = [System.IO.File]::ReadAllBytes($path); $same = ([Convert]::ToBase64String($old) -eq [Convert]::ToBase64String($new)) } } catch {}
        if ($same) { Write-Log 'Na update: banner was al de nieuwste'; return }
        $m = Update-BannerFromGitHub $true
        Send-RemoteStatus ('Na update: ' + $m)
    } catch { Write-Log "Banner na update ophalen mislukt: $_" }
})
$form.add_Shown({ $bannerAfterTimer.Start() })
$form.add_Shown({ if ($script:Config.SingleMode) { Set-SingleMode $true; Set-Status 'Let op: SINGLE SHOW-modus staat AAN (1 label per koper, geen wachtrij/effecten).' 'ok' } })
$form.add_FormClosing({ $remoteTimer.Stop() })

# ---------- Knoppen ----------
$btnStart.add_Click({
    $script:Running = -not $script:Running
    Update-StartButton
    if ($script:Running) { Set-Status 'Bezig met verbinden...' 'grijs'; Poll } else { Set-Status 'Gepauzeerd. Er wordt niets geprint.' 'grijs' }
})
$btnTest.add_Click({
    $d = [pscustomobject]@{ OrderId = '1048576213'; Buyer = '@testkoper'; Product = 'Charizard ex 199/165 - Pokemon 151 Special Illustration Rare'; Price = "$Euro 25,00"; Time = (Get-Date) }
    try { Print-Label $d; Add-Row $d 'Test' }
    catch { [System.Windows.Forms.MessageBox]::Show("Testlabel mislukt: $($_.Exception.Message)", 'Fout') | Out-Null }
})
function Show-CustomLabel {
    $f = New-Object System.Windows.Forms.Form
    $f.Text = 'Eigen sticker typen'; $f.StartPosition = 'CenterParent'; $f.FormBorderStyle = 'FixedDialog'
    $f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.ClientSize = New-Object System.Drawing.Size(420, 250)
    $f.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    try { $f.BackColor = $ThBg; $f.ForeColor = $ThText } catch {}
    $l1 = New-Object System.Windows.Forms.Label; $l1.Text = 'Grote tekst (bijv. een naam):'; $l1.Location = New-Object System.Drawing.Point(14, 12); $l1.AutoSize = $true
    $t1 = New-Object System.Windows.Forms.TextBox; $t1.Location = New-Object System.Drawing.Point(14, 36); $t1.Size = New-Object System.Drawing.Size(390, 28); $t1.MaxLength = 40
    $l2 = New-Object System.Windows.Forms.Label; $l2.Text = 'Tweede regel (mag leeg blijven):'; $l2.Location = New-Object System.Drawing.Point(14, 74); $l2.AutoSize = $true
    $t2 = New-Object System.Windows.Forms.TextBox; $t2.Location = New-Object System.Drawing.Point(14, 98); $t2.Size = New-Object System.Drawing.Size(390, 28); $t2.MaxLength = 60
    $la = New-Object System.Windows.Forms.Label; $la.Text = 'Aantal:'; $la.Location = New-Object System.Drawing.Point(14, 142); $la.AutoSize = $true
    $na = New-Object System.Windows.Forms.NumericUpDown; $na.Location = New-Object System.Drawing.Point(74, 139); $na.Size = New-Object System.Drawing.Size(60, 28); $na.Minimum = 1; $na.Maximum = 20; $na.Value = 1
    $cl = New-Object System.Windows.Forms.CheckBox; $cl.Text = 'Met logo'; $cl.Location = New-Object System.Drawing.Point(160, 141); $cl.AutoSize = $true; $cl.Checked = $true
    $bp = New-Object System.Windows.Forms.Button; $bp.Text = 'Printen'; $bp.Location = New-Object System.Drawing.Point(214, 196); $bp.Size = New-Object System.Drawing.Size(100, 34)
    $bc = New-Object System.Windows.Forms.Button; $bc.Text = 'Annuleren'; $bc.Location = New-Object System.Drawing.Point(320, 196); $bc.Size = New-Object System.Drawing.Size(86, 34); $bc.DialogResult = 'Cancel'
    $f.Controls.AddRange(@($l1, $t1, $l2, $t2, $la, $na, $cl, $bp, $bc)); $f.AcceptButton = $bp; $f.CancelButton = $bc
    $bp.add_Click({
        $txt = $t1.Text.Trim()
        if (-not $txt) { [System.Windows.Forms.MessageBox]::Show('Typ eerst de grote tekst.', 'Eigen sticker') | Out-Null; return }
        $d = [pscustomobject]@{ Custom = $true; NoLogo = (-not $cl.Checked); OrderId = '-'; Buyer = $txt; Line2 = $t2.Text.Trim(); Product = $(if ($t2.Text.Trim()) { $t2.Text.Trim() } else { '(eigen sticker)' }); Price = ''; Time = (Get-Date) }
        try {
            for ($i = 0; $i -lt [int]$na.Value; $i++) { Print-Label $d }
            Add-Row $d $(if ([int]$na.Value -gt 1) { "Eigen sticker ($([int]$na.Value)x)" } else { 'Eigen sticker' })
            Write-Log ("Eigen sticker geprint: {0} / {1} ({2}x)" -f $d.Buyer, $d.Line2, [int]$na.Value)
            Set-Status ("Eigen sticker geprint: {0}" -f $d.Buyer) 'ok'
            $f.DialogResult = 'OK'; $f.Close()
        } catch { [System.Windows.Forms.MessageBox]::Show("Printen mislukt: $($_.Exception.Message)", 'Fout') | Out-Null }
    })
    [void]$f.ShowDialog($form)
    $f.Dispose()
}
$btnCustom.add_Click({ Show-CustomLabel })
$cmbPrinter.add_SelectedIndexChanged({ $script:Config.Printer = [string]$cmbPrinter.SelectedItem; Save-Config })
$chkShows.add_CheckedChanged({ $script:Config.OnlyShows = $chkShows.Checked; Save-Config })
$chkBuyer.add_CheckedChanged({ $script:Config.PerBuyer = $chkBuyer.Checked; Save-Config })
$btnReprint.add_Click({
    if ($list.SelectedItems.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Selecteer eerst een of meer regels.', 'Herprinten') | Out-Null; return }
    foreach ($it in @($list.SelectedItems)) {
        try { Print-Label $it.Tag; $it.SubItems[4].Text = 'Herprint'; $it.ForeColor = $ThText }
        catch { [System.Windows.Forms.MessageBox]::Show("Herprinten mislukt: $($_.Exception.Message)", 'Fout') | Out-Null; break }
    }
})
$script:ActToken = {
    if (Ask-Token) { $script:BuyerMissing = $false; $script:Running = $true; Update-StartButton; Poll }
}
$btnToken.add_Click($script:ActToken)
$script:ActLog = { if (-not (Test-Path $LogPath)) { Write-Log 'Logbestand aangemaakt' }; Start-Process notepad.exe $LogPath }
$btnLog.add_Click($script:ActLog)
$script:ActLogo = {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Kies je logo'
    $dlg.Filter = 'Afbeeldingen (*.png;*.jpg;*.jpeg;*.bmp)|*.png;*.jpg;*.jpeg;*.bmp'
    if ($dlg.ShowDialog() -eq 'OK') {
        # Kopie bewaren bij de instellingen, dan maakt verplaatsen van het origineel niet uit
        $ext = [System.IO.Path]::GetExtension($dlg.FileName)
        $dest = Join-Path $DataDir ('logo' + $ext)
        if ($script:LogoImg) { $script:LogoImg.Dispose(); $script:LogoImg = $null }
        Get-ChildItem $DataDir -Filter 'logo.*' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
        Copy-Item $dlg.FileName $dest -Force
        $script:Config.LogoPath = $dest; Save-Config; Load-Logo
        if ($script:LogoImg) { [System.Windows.Forms.MessageBox]::Show('Logo ingesteld. Klik op Testlabel om te kijken hoe het eruitziet.', 'Logo') | Out-Null }
        else { [System.Windows.Forms.MessageBox]::Show('Dit bestand kon ik niet als afbeelding openen.', 'Logo') | Out-Null }
    }
}
$btnLogo.add_Click($script:ActLogo)
function Show-LabelSettings {
    $f = New-Object System.Windows.Forms.Form
    $f.Text = 'Instellingen'; $f.Size = New-Object System.Drawing.Size(560, 640)
    $f.StartPosition = 'CenterParent'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.Font = $form.Font

    $l1 = New-Object System.Windows.Forms.Label
    $l1.Text = "Labelformaat (kies het formaat met 11352 of 25 x 54 mm):"
    $l1.Location = New-Object System.Drawing.Point(15, 15); $l1.AutoSize = $true; $f.Controls.Add($l1)
    $cmb = New-Object System.Windows.Forms.ComboBox
    $cmb.DropDownStyle = 'DropDownList'; $cmb.Location = New-Object System.Drawing.Point(15, 40); $cmb.Size = New-Object System.Drawing.Size(510, 28)
    $f.Controls.Add($cmb)
    $pset = New-Object System.Drawing.Printing.PrinterSettings
    if ($script:Config.Printer) { $pset.PrinterName = $script:Config.Printer }
    [void]$cmb.Items.Add('Automatisch')
    $names = @()
    if ($pset.IsValid) {
        foreach ($p in $pset.PaperSizes) {
            $txt = "{0}   ({1:N0} x {2:N0} mm)" -f $p.PaperName, ($p.Width * 0.254), ($p.Height * 0.254)
            [void]$cmb.Items.Add($txt); $names += $p.PaperName
        }
    }
    foreach ($cs in @(@('CUSTOM:350x110', 'Eigen maat: 89 x 28 mm (99010)'), @('CUSTOM:350x142', 'Eigen maat: 89 x 36 mm (99012)'), @('CUSTOM:213x98', 'Eigen maat: 54 x 25 mm (11352)'), @('CUSTOM:224x126', 'Eigen maat: 57 x 32 mm (11354)'))) {
        [void]$cmb.Items.Add($cs[1]); $names += $cs[0]
    }
    $cmb.SelectedIndex = 0
    if ($script:Config.PaperName) { $i = [array]::IndexOf($names, [string]$script:Config.PaperName); if ($i -ge 0) { $cmb.SelectedIndex = $i + 1 } }

    function New-Num($label, $y, $min, $max, $inc, $dec, $val) {
        $lb = New-Object System.Windows.Forms.Label
        $lb.Text = $label; $lb.Location = New-Object System.Drawing.Point(15, ($y + 3)); $lb.AutoSize = $true; $f.Controls.Add($lb)
        $n = New-Object System.Windows.Forms.NumericUpDown
        $n.Location = New-Object System.Drawing.Point(330, $y); $n.Size = New-Object System.Drawing.Size(90, 28)
        $n.Minimum = $min; $n.Maximum = $max; $n.Increment = $inc; $n.DecimalPlaces = $dec
        $n.Value = [decimal][Math]::Min($max, [Math]::Max($min, [double]$val)); $f.Controls.Add($n)
        return $n
    }
    $nX = New-Num 'Naar rechts schuiven (mm, min = naar links):' 85 -15 15 0.5 1 $script:Config.OffXmm
    $nY = New-Num 'Naar beneden schuiven (mm, min = omhoog):' 120 -15 15 0.5 1 $script:Config.OffYmm
    $nS = New-Num 'Grootte (%):' 155 30 300 5 0 $script:Config.ScalePct

    $lbW = New-Object System.Windows.Forms.Label
    $lbW.Text = "Break herkennen aan deze woorden in de producttitel (met komma's):"
    $lbW.Location = New-Object System.Drawing.Point(15, 198); $lbW.AutoSize = $true; $f.Controls.Add($lbW)
    $txtW = New-Object System.Windows.Forms.TextBox
    $txtW.Location = New-Object System.Drawing.Point(15, 222); $txtW.Size = New-Object System.Drawing.Size(510, 28)
    $txtW.Text = [string]$script:Config.BreakWords; $f.Controls.Add($txtW)

    $lbU = New-Object System.Windows.Forms.Label
    $lbU.Text = "Update-adres (link naar de GitHub-pagina van de stickerprinter):"
    $lbU.Location = New-Object System.Drawing.Point(15, 258); $lbU.AutoSize = $true; $f.Controls.Add($lbU)
    $txtU = New-Object System.Windows.Forms.TextBox
    $txtU.Location = New-Object System.Drawing.Point(15, 282); $txtU.Size = New-Object System.Drawing.Size(380, 28)
    $txtU.Text = [string]$script:Config.UpdateUrl; $f.Controls.Add($txtU)
    $bUpd = New-Object System.Windows.Forms.Button
    $bUpd.Text = 'Nu controleren'; $bUpd.Location = New-Object System.Drawing.Point(405, 280); $bUpd.Size = New-Object System.Drawing.Size(120, 30)
    $bUpd.add_Click({ & $apply; Check-Update $true; if ($script:RestartAfterClose) { $f.Close() } })
    $f.Controls.Add($bUpd)

    $info = New-Object System.Windows.Forms.TextBox
    $info.Multiline = $true; $info.ReadOnly = $true; $info.ScrollBars = 'Vertical'
    $chkPaid = New-Object System.Windows.Forms.CheckBox
    $chkPaid.Text = 'Alleen printen als de order betaald is en de naam erbij staat'
    $chkPaid.Location = New-Object System.Drawing.Point(15, 318); $chkPaid.AutoSize = $true
    $chkPaid.Checked = [bool]$script:Config.RequirePaid; $f.Controls.Add($chkPaid)

    $info.Location = New-Object System.Drawing.Point(15, 348); $info.Size = New-Object System.Drawing.Size(510, 75)
    $info.Text = if ($script:LastDiag) { "Laatste print:`r`n" + ($script:LastDiag -replace ' \| ', "`r`n") } else { 'Druk op Testlabel om de printergegevens te zien.' }
    $f.Controls.Add($info)

    $apply = {
        if ($cmb.SelectedIndex -le 0) { $script:Config.PaperName = '' } else { $script:Config.PaperName = $names[$cmb.SelectedIndex - 1] }
        $script:Config.OffXmm = [double]$nX.Value; $script:Config.OffYmm = [double]$nY.Value; $script:Config.ScalePct = [double]$nS.Value
        $script:Config.BreakWords = $txtW.Text.Trim()
        $script:Config.UpdateUrl = $txtU.Text.Trim()
        $script:Config.RequirePaid = $chkPaid.Checked
        Save-Config
    }
    $bTest = New-Object System.Windows.Forms.Button
    $bTest.Text = 'Opslaan + testlabel'; $bTest.Location = New-Object System.Drawing.Point(15, 515); $bTest.Size = New-Object System.Drawing.Size(160, 32)
    $bTest.add_Click({
        & $apply
        $d = [pscustomobject]@{ OrderId = '1048576213'; Buyer = '@testkoper'; Product = 'Testlabel'; Price = ''; Time = (Get-Date) }
        try { Print-Label $d } catch { [System.Windows.Forms.MessageBox]::Show("Testlabel mislukt: $($_.Exception.Message)", 'Fout') | Out-Null }
        if ($script:LastDiag) { $info.Text = "Laatste print:`r`n" + ($script:LastDiag -replace ' \| ', "`r`n") }
    })
    $f.Controls.Add($bTest)
    $bReset = New-Object System.Windows.Forms.Button
    $bReset.Text = 'Standaard'; $bReset.Location = New-Object System.Drawing.Point(185, 515); $bReset.Size = New-Object System.Drawing.Size(100, 32)
    $bReset.add_Click({ $cmb.SelectedIndex = 0; $nX.Value = 0; $nY.Value = 0; $nS.Value = 100 })
    $f.Controls.Add($bReset)
    $bOk = New-Object System.Windows.Forms.Button
    $bOk.Text = 'Opslaan en sluiten'; $bOk.Location = New-Object System.Drawing.Point(375, 515); $bOk.Size = New-Object System.Drawing.Size(150, 32)
    $bOk.add_Click({ & $apply; $f.Close() })
    $f.Controls.Add($bOk)
    $grpX = New-Object System.Windows.Forms.GroupBox; $grpX.Text = 'Sleutel, logo en logboek'; $grpX.Location = New-Object System.Drawing.Point(15, 432); $grpX.Size = New-Object System.Drawing.Size(510, 70)
    $x1 = New-Object System.Windows.Forms.Button; $x1.Text = 'API-sleutel wijzigen'; $x1.Location = New-Object System.Drawing.Point(10, 24); $x1.Size = New-Object System.Drawing.Size(140, 32)
    $x1.add_Click({ & $script:ActToken })
    $x2 = New-Object System.Windows.Forms.Button; $x2.Text = 'Logo kiezen'; $x2.Location = New-Object System.Drawing.Point(158, 24); $x2.Size = New-Object System.Drawing.Size(105, 32)
    $x2.add_Click({ & $script:ActLogo })
    $x3 = New-Object System.Windows.Forms.Button; $x3.Text = 'Logo weghalen'; $x3.Location = New-Object System.Drawing.Point(271, 24); $x3.Size = New-Object System.Drawing.Size(115, 32)
    $x3.add_Click({ & $script:ActNoLogo })
    $x4 = New-Object System.Windows.Forms.Button; $x4.Text = 'Logbestand'; $x4.Location = New-Object System.Drawing.Point(394, 24); $x4.Size = New-Object System.Drawing.Size(106, 32)
    $x4.add_Click({ & $script:ActLog })
    $grpX.Controls.AddRange(@($x1, $x2, $x3, $x4)); $f.Controls.Add($grpX)
    try { Apply-FormTheme $f } catch {}
    [void]$f.ShowDialog($form)
}
$btnCal.add_Click({ Show-LabelSettings })

$btnHelp.add_Click({
    $help = Join-Path $PSScriptRoot 'LEES MIJ EERST - Uitleg.txt'
    if (Test-Path $help) { Start-Process notepad.exe ('"' + $help + '"') }
    else { [System.Windows.Forms.MessageBox]::Show('Uitlegbestand niet gevonden. Het hoort in dezelfde map te staan als het programma.', 'Uitleg') | Out-Null }
})
$script:ActNoLogo = {
    if ($script:LogoImg) { $script:LogoImg.Dispose(); $script:LogoImg = $null }
    $script:Config.LogoPath = ''; Save-Config
    [System.Windows.Forms.MessageBox]::Show('Logo weggehaald. Stickers worden weer zonder logo geprint.', 'Logo') | Out-Null
}
$btnNoLogo.add_Click($script:ActNoLogo)
$form.add_FormClosing({
    param($s, $e)
    if ($script:FlashActive -and -not $script:RestartAfterClose) {
        $ans = [System.Windows.Forms.MessageBox]::Show("Er loopt nog een flashsale.`n`nAls je nu afsluit, worden de normale prijzen pas teruggezet zodra je de stickerprinter weer opstart.`n`nToch afsluiten?", 'Flashsale loopt', 'YesNo', 'Warning', 'Button2')
        if ($ans -ne 'Yes') { $e.Cancel = $true; return }
    }
    $timer.Stop(); $flashTimer.Stop(); $updTimer.Stop(); Save-Config; Save-Seen; Save-Buyers
})

$form.add_Shown({
    Check-Update $false
    $updTimer.Start()
    if ($script:RestartAfterClose) { return }
    try { Init-Flash } catch { Write-Log "Flashsales starten mislukt: $_" }
    if (-not $cmbPrinter.SelectedItem) {
        [System.Windows.Forms.MessageBox]::Show('Geen DYMO-printer gevonden in Windows. Kies je printer bovenin, of installeer eerst DYMO Connect.', 'Printer') | Out-Null
    }
    if (-not (Get-Token)) { [void](Ask-Token) }
    if (Get-Token) { $script:Running = $true; Update-StartButton; Poll }
    else { Update-StartButton; Set-Status 'Geen API-sleutel ingesteld. Ga naar Instellingen > "API-sleutel wijzigen".' 'fout' }
    $timer.Start()
})

Load-Logo
Refresh-Buyers
Update-StartButton

# ---------- Zwart-goud thema toepassen ----------
function Set-DarkButton($b) {
    $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderColor = $ThGold2; $b.FlatAppearance.BorderSize = 1
    $b.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(55, 42, 24)
    $b.FlatAppearance.MouseDownBackColor = [System.Drawing.Color]::FromArgb(80, 60, 30)
    $b.UseVisualStyleBackColor = $false
}
function Apply-Theme($ctl) {
    foreach ($c in @($ctl.Controls)) {
        try {
            if ($c -is [System.Windows.Forms.Button]) {
                $special = ($c.BackColor.ToArgb() -ne [System.Drawing.SystemColors]::Control.ToArgb() -and $c.BackColor.ToArgb() -ne $ThDark.ToArgb())
                Set-DarkButton $c
                if (-not $special) { $c.BackColor = $ThDark; $c.ForeColor = $ThText }
                elseif ($c.ForeColor.ToArgb() -eq [System.Drawing.SystemColors]::ControlText.ToArgb()) { $c.ForeColor = $ThText }
            } elseif ($c -is [System.Windows.Forms.RadioButton] -and $c.Appearance -eq 'Button') {
                $c.FlatStyle = 'Flat'; $c.FlatAppearance.BorderColor = $ThGold2; $c.UseVisualStyleBackColor = $false
                if (-not $c.Checked) { $c.BackColor = $ThDark; $c.ForeColor = $ThText }
            } elseif ($c -is [System.Windows.Forms.CheckBox] -or $c -is [System.Windows.Forms.RadioButton]) {
                $c.ForeColor = $ThText
            } elseif ($c -is [System.Windows.Forms.TextBox] -or $c -is [System.Windows.Forms.NumericUpDown]) {
                $c.BackColor = $ThField; $c.ForeColor = $ThText; $c.BorderStyle = 'FixedSingle'
            } elseif ($c -is [System.Windows.Forms.ComboBox]) {
                $c.BackColor = $ThField; $c.ForeColor = $ThText; $c.FlatStyle = 'Flat'
            } elseif ($c -is [System.Windows.Forms.ListBox]) {
                if ($c.BackColor.ToArgb() -eq [System.Drawing.SystemColors]::Window.ToArgb()) { $c.BackColor = $ThField; $c.ForeColor = $ThText }
            } elseif ($c -is [System.Windows.Forms.ListView]) {
                $c.BackColor = [System.Drawing.Color]::FromArgb(16, 13, 15); $c.ForeColor = $ThText; $c.GridLines = $false; $c.BorderStyle = 'None'
                $c.OwnerDraw = $true
                $c.add_DrawColumnHeader({ param($s, $e)
                    $bg = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(30, 23, 17)); $e.Graphics.FillRectangle($bg, $e.Bounds); $bg.Dispose()
                    $pen = New-Object System.Drawing.Pen($ThLine); $e.Graphics.DrawLine($pen, $e.Bounds.Left, $e.Bounds.Bottom - 1, $e.Bounds.Right, $e.Bounds.Bottom - 1); $e.Graphics.DrawLine($pen, $e.Bounds.Right - 1, $e.Bounds.Top + 4, $e.Bounds.Right - 1, $e.Bounds.Bottom - 4); $pen.Dispose()
                    $f = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
                    $r = New-Object System.Drawing.Rectangle(($e.Bounds.X + 6), $e.Bounds.Y, ($e.Bounds.Width - 8), $e.Bounds.Height)
                    [System.Windows.Forms.TextRenderer]::DrawText($e.Graphics, $e.Header.Text, $f, $r, $ThGold, [System.Windows.Forms.TextFormatFlags]'VerticalCenter, Left, EndEllipsis'); $f.Dispose()
                })
                $c.add_DrawItem({ param($s, $e) $e.DrawDefault = $true })
                $c.add_DrawSubItem({ param($s, $e) $e.DrawDefault = $true })
            } elseif ($c -is [System.Windows.Forms.DataGridView]) {
                $c.EnableHeadersVisualStyles = $false; $c.BackgroundColor = [System.Drawing.Color]::FromArgb(16, 13, 15); $c.GridColor = $ThLine; $c.BorderStyle = 'None'
                $c.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(16, 13, 15); $c.DefaultCellStyle.ForeColor = $ThText
                $c.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(70, 54, 26); $c.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::White
                $c.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(30, 23, 17); $c.ColumnHeadersDefaultCellStyle.ForeColor = $ThGold
                $c.ColumnHeadersDefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(30, 23, 17)
                $c.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
                $c.RowHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(30, 23, 17); $c.ColumnHeadersBorderStyle = 'Single'
            } elseif ($c -is [System.Windows.Forms.GroupBox]) {
                $c.ForeColor = $ThGold; $c.BackColor = $ThPanel
            } elseif ($c -is [System.Windows.Forms.Label]) {
                $fc = $c.ForeColor.ToArgb()
                if ($fc -eq [System.Drawing.SystemColors]::ControlText.ToArgb()) { $c.ForeColor = $ThText }
                if ($c.BackColor.ToArgb() -eq [System.Drawing.SystemColors]::Control.ToArgb()) { $c.BackColor = [System.Drawing.Color]::Transparent }
            } elseif ($c -is [System.Windows.Forms.TabControl]) {
                # geen grijze Windows-tabbladen: die vervangen we door gouden knoppen
            } elseif ($c -is [System.Windows.Forms.TabPage] -or $c -is [System.Windows.Forms.Panel] -or $c -is [System.Windows.Forms.FlowLayoutPanel]) {
                if ($c.BackColor.ToArgb() -eq [System.Drawing.SystemColors]::Control.ToArgb() -or $c -is [System.Windows.Forms.TabPage]) { $c.BackColor = $ThBg }
                $c.ForeColor = $ThText
            }
        } catch {}
        if ($c.Controls.Count -gt 0 -and -not ($c -is [System.Windows.Forms.DataGridView]) -and -not ($c -is [System.Windows.Forms.NumericUpDown])) { Apply-Theme $c }
    }
}
function Apply-FormTheme($frm) {
    $frm.BackColor = $ThBg; $frm.ForeColor = $ThText
    Apply-Theme $frm
}

# Tabbladen als gouden knoppen
$script:NavButtons = @()
function Build-Nav {
    $tabs.Appearance = 'FlatButtons'; $tabs.ItemSize = New-Object System.Drawing.Size(0, 1); $tabs.SizeMode = 'Fixed'
    $nav = New-Object System.Windows.Forms.FlowLayoutPanel
    $nav.Location = New-Object System.Drawing.Point(12, 88); $nav.Size = New-Object System.Drawing.Size(($form.ClientSize.Width - 24), 34)
    $nav.Anchor = 'Top,Left,Right'; $nav.BackColor = $ThBg; $nav.WrapContents = $false
    $form.Controls.Add($nav)
    $tabs.Top = 126; $tabs.Height = $tabs.Height - 34
    foreach ($tp in $tabs.TabPages) {
        $b = New-Object System.Windows.Forms.Button
        $b.Text = $tp.Text; $b.AutoSize = $true; $b.Height = 30; $b.Margin = New-Object System.Windows.Forms.Padding(0, 0, 6, 0)
        $b.Padding = New-Object System.Windows.Forms.Padding(8, 0, 8, 0)
        $b.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
        Set-DarkButton $b; $b.TabStop = $false; $b.Tag = $tp
        $b.add_Click({ param($s, $e) $tabs.SelectedTab = $s.Tag })
        $tp.add_TextChanged({ param($s, $e) foreach ($nb in $script:NavButtons) { if ($nb.Tag -eq $s) { $nb.Text = $s.Text } } })
        $nav.Controls.Add($b); $script:NavButtons += $b
    }
    $tabs.add_SelectedIndexChanged({ Update-Nav })
    Update-Nav
}
function Update-Nav {
    foreach ($b in $script:NavButtons) {
        if ($b.Tag -eq $tabs.SelectedTab) { $b.BackColor = $ThGold; $b.ForeColor = [System.Drawing.Color]::FromArgb(20, 14, 8) }
        else { $b.BackColor = $ThDark; $b.ForeColor = $ThText }
    }
}

try { Apply-FormTheme $form; Build-Nav; $status.BackColor = [System.Drawing.Color]::Transparent } catch { Write-Log "Thema toepassen mislukt: $_" }
try {
    # witte rand van de tabbladen wegknippen
    $tabs.Region = New-Object System.Drawing.Region($tabs.DisplayRectangle)
    $tabs.add_Resize({ try { $tabs.Region = New-Object System.Drawing.Region($tabs.DisplayRectangle) } catch {} })
    $btnQNext.FlatAppearance.BorderColor = $ThGold
    $btnQNext.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(246, 210, 125)
    $btnQNext.FlatAppearance.MouseDownBackColor = [System.Drawing.Color]::FromArgb(205, 160, 70)
} catch { Write-Log "Opmaak afronden mislukt: $_" }
# Na minimaliseren (-) en terughalen: alles opnieuw indelen, zodat de wachtrij zichtbaar blijft
$script:LastWinState = $form.WindowState
$form.add_Resize({
    try {
        $st = $form.WindowState
        if ($st -ne 'Minimized' -and $script:LastWinState -eq 'Minimized') {
            $tabs.Region = New-Object System.Drawing.Region($tabs.DisplayRectangle)
            $flQOpt.PerformLayout(); $tabQueue.PerformLayout(); $form.PerformLayout()
            Fit-QueueColumns; $listQ.Invalidate(); $form.Refresh()
        }
        $script:LastWinState = $st
    } catch {}
})
[System.Windows.Forms.Application]::Run($form)
try { $script:InstanceMutex.ReleaseMutex() } catch {}
if ($script:RestartAfterClose) {
    Start-Process powershell.exe -ArgumentList @('-NoProfile','-STA','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File', ('"' + (Join-Path $PSScriptRoot 'WhatnotStickerprinter.ps1') + '"'))
}
} catch {
    [System.Windows.Forms.MessageBox]::Show("Er ging iets mis bij het starten:`n`n$($_.Exception.Message)", 'Whatnot Stickerprinter') | Out-Null
}
